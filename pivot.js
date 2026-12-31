// ============================================================================
// PIVOT TABLES (Tablas dinámicas) - Excel-like compact layout in Spanish
//   * workbook.pivots = [{ id, name, sheet, location, source:{sheet,ref},
//       rows:[field], cols:[field|'__values'], values:[{field,agg,name}],
//       filters:[{field,selected:null|[values]}], hidden:{field:[values]},
//       grandRows, grandCols, area }]
//   * Imported pivots keep Excel's output until "Actualizar"
// ============================================================================

(function () {
  const { indexToCol, parseCoord, colToIndex } = window.ExcelUtils;
  const App = () => window.MauriApp;
  const VALUES = '__values';
  const AGG_LABEL = { sum: 'Suma', count: 'Cuenta', average: 'Promedio', max: 'Máx', min: 'Mín', product: 'Producto', countNums: 'Contar números' };
  const T = {
    rowLabels: 'Etiquetas de fila', colLabels: 'Etiquetas de columna', grand: 'Total general', all: '(Todas)',
    many: '(Varios elementos)', blank: '(en blanco)', values: 'Valores', total: 'Total'
  };
  const STYLE = {
    header: { bold: true, bg: '#dce6f1', border: { bottom: true } },
    subtotal: { bold: true },
    grand: { bold: true, bg: '#dce6f1', border: { top: true } },
    filterLabel: { bold: true },
    item: {}
  };

  const wb = () => App().getWorkbook();
  const pivots = () => (wb().pivots = wb().pivots || []);

  // Remanente (Requerimiento Vs Proyeccion, "Weeks x FechaProduccion Orders" and "Weeks x FechaProduccion"): on the first row field (Flor General)
  // a negative week whose shortage is fully covered by the surplus of the week right before (positive total of
  // that week) is painted orange instead of red. Only the colour changes; one week of carry (no shelf-life data yet).
  const CARRY_PIVOTS = new Set(['pv_weeks_orders', 'pv_weeks_fp']);
  // Reunion view ("Probando"), laid out like the Reunion sheet: one row per flower (and per product, Flor 123); with a
  // week opened, each day (Fecha Produccion) and the week's total are 7 columns Inv · Min · Cor · Comp · Bot · Req · Fal. Inv = what was left the day before
  // (today: the inventory, as in Reunion), Cor = corte + compra, Bot = Cor / 100, Req = orders, Fal = Inv + Cor - Req.
  // The balance carries day after day from today on, across the weeks too (as Reunion).
  const REUNION_PIVOTS = new Set(['pv_probando']);
  // only ONE inventory counts (INVENTARIO or INVENTARIO VIERNES; both are today's stock, together they count twice)
  const ONE_INV_PIVOTS = new Set(['pv_probando', 'pv_weeks_orders', 'pv_weeks_fp', 'pv_weeks_dias']);
  const ORANGE = { bg: '#fcd5b4', color: '#974706' };
  // Desglose: clicking a number of a flower's row (first row field) opens a panel on the right with what makes
  // that week: Corte / Compra / Inventario by Flor 123 + Grado (when it has one), the requirement (FIRME / ESTIMADO, by
  // customer) and dif. Uses this computer's filters and Corte Diario / Semanal, like the table.
  const PANEL_PIVOTS = new Set(['pv_weeks_orders', 'pv_probando']); // pv_probando: "Probando", copy of Orders to try new things
  const minState = {}; // pivot id -> { cells: { coord: flower / product name }, sheet, source }: the Min cells drawn now
  const panelState = {}; // pivot id -> { cells: { coord: { flor, week } }, view, cut } of what is drawn now

  function escapeHtml(s) {
    return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function parseRange(ref) {
    const [a, b] = String(ref).replace(/\$/g, '').split(':').map(parseCoord);
    if (!a) return null;
    const e = b || a;
    return { r1: Math.min(a.row, e.row), r2: Math.max(a.row, e.row), c1: Math.min(a.col, e.col), c2: Math.max(a.col, e.col) };
  }
  const rangeStr = g => `${indexToCol(g.c1)}${g.r1}:${indexToCol(g.c2)}${g.r2}`;

  // ---------------------------------------------------------------- source data
  // used area of a sheet: header row 1, columns up to the last header, rows up to the last value in column A
  function autoRange(sheetName) {
    const sheet = wb().sheets[sheetName];
    if (!sheet) return null;
    let lastC = 0, lastR = 1;
    for (const coord in sheet.cells) {
      // only row 1 and column A decide the range: the other cells (hundreds of thousands) are skipped at once
      const second = coord.charCodeAt(1);
      const inColA = coord.charCodeAt(0) === 65 && second >= 48 && second <= 57;
      const inRow1 = coord.charCodeAt(coord.length - 1) === 49 && coord.charCodeAt(coord.length - 2) > 57;
      if (!inColA && !inRow1) continue;
      const cell = sheet.cells[coord];
      const pc = parseCoord(coord);
      if (!pc) continue;
      if (pc.row === 1 && cell.v !== undefined && cell.v !== '') lastC = Math.max(lastC, pc.col);
      if (pc.col === 1 && pc.row > lastR && cell.v !== undefined && cell.v !== '') lastR = pc.row;
    }
    return lastC ? { r1: 1, c1: 1, r2: lastR, c2: lastC } : null;
  }

  // calculated field formula like 'Total Tallos 1'-'Total de tallos 2' (field names in quotes, numbers, + - * / and parentheses)
  // registros de una hoja que no está en el motor de fórmulas (sim.js: el Append sin simulación), como readSourceNow
  const sheetRecCache = new WeakMap();
  function recordsFromSheet(p, sheet) {
    if (!sheet || !sheet.cells) return { fields: [], records: [] };
    const hit = sheetRecCache.get(sheet);
    const ck = JSON.stringify(p.calcFields || []);
    if (hit && hit.ck === ck) return hit;
    const c = sheet.cells;
    const fields = [];
    let maxC = 0;
    for (const coord of Object.keys(c)) { const m = /^([A-Z]+)1$/.exec(coord); if (m) maxC = Math.max(maxC, colToIndex(m[1])); }
    for (let i = 1; i <= maxC; i++) { const v = (c[indexToCol(i) + '1'] || {}).v; fields.push(v === '' || v == null ? `Columna${i}` : String(v)); }
    const records = [];
    const maxR = sheet.maxRow || 0;
    for (let r = 2; r <= maxR; r++) {
      const rec = {};
      let any = false;
      fields.forEach((f, i) => { let v = (c[indexToCol(i + 1) + r] || {}).v; if (v === '' || v === undefined) v = null; if (v !== null) any = true; rec[f] = v; });
      if (any) records.push(rec);
    }
    for (const cf of p.calcFields || []) { const fn = calcFieldFn(cf.formula); for (const rec of records) rec[cf.name] = fn(rec); if (!fields.includes(cf.name)) fields.push(cf.name); }
    const out = { ck, fields, records };
    sheetRecCache.set(sheet, out);
    return out;
  }
  function calcFieldFn(formula) {
    const tokens = String(formula).replace(/^=/, '').match(/'(?:[^']|'')*'|\d+(?:\.\d+)?|[-+*/()]|\S/g) || [];
    let i = 0;
    const peek = () => tokens[i];
    const expr = () => { let node = term(); while (peek() === '+' || peek() === '-') { const op = tokens[i++]; node = { op, a: node, b: term() }; } return node; };
    const term = () => { let node = factor(); while (peek() === '*' || peek() === '/') { const op = tokens[i++]; node = { op, a: node, b: factor() }; } return node; };
    const factor = () => {
      const t = tokens[i++];
      if (t === '(') { const node = expr(); i++; return node; }
      if (t === '-') return { op: '-', a: { num: 0 }, b: factor() };
      if (t && t[0] === "'") return { field: t.slice(1, -1).replace(/''/g, "'") };
      return { num: Number(t) || 0 };
    };
    const tree = expr();
    const run = (n, rec) => {
      if ('num' in n) return n.num;
      if ('field' in n) { const v = rec[n.field]; return typeof v === 'number' ? v : Number(v) || 0; }
      const a = run(n.a, rec), b = run(n.b, rec);
      return n.op === '+' ? a + b : n.op === '-' ? a - b : n.op === '*' ? a * b : (b ? a / b : 0);
    };
    return rec => run(tree, rec);
  }

  // ---- what was read from each source (e.g. Append: ~7,000 rows x 30 columns), kept until it changes.
  //   Reading it cell by cell takes ~300 ms; every pivot, +/-, filter and the field panel used to read it
  //   again. The copy is dropped on ANY change that can reach a source: a recalculation of this book that
  //   is not only a pivot's own output (the formula engine reports every edit, undo, remote delta...),
  //   cells arriving from the server (onRemoteCells), a sheet replaced or another book (object identity)
  //   and the "Actualizar" button. Records are only read by the pivots, never changed.
  const sourceCache = new Map();
  let ownRecalc = false; // a pivot redrawing its own output: the sources did not change
  function dropSourceCache() { sourceCache.clear(); }
  // the cells of the sheets a pivot is about to redraw, to know afterwards which ones it changed
  function snapCells(names) {
    const snap = new Map();
    for (const name of new Set(names)) {
      const sheet = wb().sheets[name];
      if (!sheet || !sheet.cells) continue;
      const cells = new Map();
      for (const [coord, cell] of Object.entries(sheet.cells)) cells.set(coord, JSON.stringify(cell));
      snap.set(name, { sheet, cellsObj: sheet.cells, cells, def: defOf(name) });
    }
    return snap;
  }
  // after a pivot redrew its output: only the formulas that read the cells it changed are recalculated
  // (not the whole book, ~100 ms on Requerimiento Vs Proyeccion) and the sheet is drawn again as before.
  // Without a snapshot, or when a sheet was replaced meanwhile, everything is recalculated like before.
  function recalcOwn(snap) {
    ownRecalc = true;
    try {
      const changes = snap ? changedSince(snap) : null;
      const engine = App().getEngine();
      if (!changes || !engine || !engine.recalculateCells) { App().recalcAndRender(); return; }
      if (changes.length) engine.recalculateCells(changes);
      App().render();
    } finally { ownRecalc = false; }
  }
  // the same cell written in another order (server / page) is not a change
  const sorted = x => (x && typeof x === 'object' && !Array.isArray(x) ? Object.fromEntries(Object.keys(x).sort().map(k => [k, sorted(x[k])])) : x);
  const stable = text => JSON.stringify(sorted(JSON.parse(text)));
  // what else a pivot sheet saves: its tables' definition and the sheet's own properties
  const defOf = name => stable(JSON.stringify([pivots().filter(p => p.sheet === name), { ...wb().sheets[name], cells: 0 }]));
  // a table seen with this computer's own view always goes through the usual save
  const redefined = (snap, name) => pivots().some(p => p.sheet === name && (personalOf(p) || corteOf(p) === 'diario')) || !snap.has(name) || snap.get(name).def !== defOf(name);
  function changedSince(snap) {
    const changes = [];
    for (const [name, before] of snap) {
      const sheet = wb().sheets[name];
      if (sheet !== before.sheet || !sheet.cells || sheet.cells !== before.cellsObj) return null;
      for (const [coord, cell] of Object.entries(sheet.cells)) {
        const was = before.cells.get(coord), now = JSON.stringify(cell);
        if (was !== now && (was === undefined || stable(was) !== stable(now))) changes.push([name, coord]);
      }
      for (const coord of before.cells.keys()) if (!(coord in sheet.cells)) changes.push([name, coord]);
      if (changes.length > 20000) return null;
    }
    return changes;
  }
  // registered after every script has loaded, so it runs after the hooks that add cells (corsync)
  setTimeout(() => {
    const Engine = window.FormulaEngine;
    if (!Engine || !Engine.beforeRecalc) return;
    Engine.beforeRecalc.push((workbook, changed) => {
      if (!sourceCache.size || !App()) return;
      // a book being loaded or followed in the background may become this one (conservative: re-read)
      if (workbook !== wb()) { dropSourceCache(); return; }
      if (!changed) { if (!ownRecalc) dropSourceCache(); return; }
      // cells changed only inside sheets that just show pivots (and are no source) cannot change a source
      const hosts = new Set(pivots().map(p => p.sheet));
      for (const p of pivots()) if (p.source) hosts.delete(p.source.sheet);
      if (changed.some(key => !hosts.has(key.slice(0, key.lastIndexOf('!'))))) dropSourceCache();
    });
  }, 0);

  let rawSource = false; // sim.js: la tabla "de antes" lee el Append sin simulación tal cual (no está en el motor)
  function readSource(p) {
    const sheetObj = wb().sheets[p.source.sheet];
    if (rawSource) { const r = recordsFromSheet(p, sheetObj); return { fields: [...r.fields], records: r.records }; }
    const key = `${p.source.sheet}\u0001${p.source.ref}\u0001${JSON.stringify(p.calcFields || [])}`;
    const hit = sourceCache.get(key);
    if (hit && hit.sheetObj === sheetObj && sheetObj && hit.cells === sheetObj.cells) return { fields: [...hit.fields], records: hit.records };
    const out = readSourceNow(p);
    if (sheetObj) sourceCache.set(key, { sheetObj, cells: sheetObj.cells, fields: out.fields, records: out.records });
    return { fields: [...out.fields], records: out.records };
  }

  function readSourceNow(p) {
    const g = p.source.ref === 'auto' ? autoRange(p.source.sheet) : parseRange(p.source.ref);
    const engine = App().getEngine();
    if (!g || !wb().sheets[p.source.sheet]) throw new Error(`No se encontró el origen ${p.source.sheet}!${p.source.ref}`);
    const fields = [];
    for (let c = g.c1; c <= g.c2; c++) {
      const v = engine.getCellValue(p.source.sheet, `${indexToCol(c)}${g.r1}`);
      fields.push(v === '' || v === null || v === undefined ? `Columna${c - g.c1 + 1}` : String(v));
    }
    const records = [];
    const cells = wb().sheets[p.source.sheet].cells || {};
    const colNames = fields.map((f, i) => indexToCol(g.c1 + i));
    for (let r = g.r1 + 1; r <= g.r2; r++) {
      const rec = {};
      let any = false;
      fields.forEach((f, i) => {
        const cell = cells[colNames[i] + r];
        // only formulas need the engine
        let v = !cell ? null : cell.f ? engine.getCellValue(p.source.sheet, colNames[i] + r) : cell.v;
        if (v === '' || v === undefined) v = null;
        if (v !== null) any = true;
        rec[f] = v;
      });
      if (any) records.push(rec);
    }
    for (const cf of p.calcFields || []) {
      const fn = calcFieldFn(cf.formula);
      for (const rec of records) rec[cf.name] = fn(rec);
      if (!fields.includes(cf.name)) fields.push(cf.name);
    }
    return { fields, records };
  }

  const itemKey = v => (v === null || v === undefined || v === '' ? '\u0000blank' : typeof v === 'number' ? `n:${v}` : `s:${String(v).toLowerCase()}`);
  const itemLabel = v => (v === null || v === undefined || v === '' ? T.blank : v);
  const COLLATOR = new Intl.Collator('es', { sensitivity: 'base', numeric: true }); // built once: localeCompare made one per comparison
  function compareItems(a, b) {
    const ka = a === null || a === undefined || a === '', kb = b === null || b === undefined || b === '';
    if (ka || kb) return ka === kb ? 0 : ka ? 1 : -1;
    if (typeof a === 'number' && typeof b === 'number') return a - b;
    if (typeof a === 'number') return -1;
    if (typeof b === 'number') return 1;
    return COLLATOR.compare(String(a), String(b));
  }

  function aggregate(agg, values) {
    const nums = values.filter(v => typeof v === 'number');
    switch (agg) {
      case 'count': { const n = values.filter(v => v !== null && v !== undefined && v !== '').length; return n || null; }
      case 'countNums': return nums.length || null;
      case 'average': return nums.length ? nums.reduce((s, x) => s + x, 0) / nums.length : null;
      case 'max': return nums.length ? Math.max(...nums) : null;
      case 'min': return nums.length ? Math.min(...nums) : null;
      case 'product': return nums.length ? nums.reduce((s, x) => s * x, 1) : null;
      default: return nums.length ? Number(nums.reduce((s, x) => s + x, 0).toPrecision(15)) : null;
    }
  }

  // week of Plan de cosecha, as Append's Semana Prod (appendBuilder.js planWeek): Saturday..Friday,
  // = ISO week of date + 2 (2027: Fri 01-ene is week 53, week 1 = 02-ene..08-ene)
  function planWeek(serial) {
    const d = new Date(Date.UTC(1899, 11, 30) + (Math.floor(serial) + 2) * 86400000);
    d.setUTCDate(d.getUTCDate() + 3 - ((d.getUTCDay() + 6) % 7));
    const jan1 = Date.UTC(d.getUTCFullYear(), 0, 1);
    return Math.floor((d - jan1) / 86400000 / 7) + 1;
  }
  // current week: of Plan de cosecha (Sat..Fri), or ISO (Mon..Sun) for a pivot whose weekFrom says iso (Table Galleria)
  function currentWeek(p) {
    const now = new Date();
    const serial = Math.round((Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) - Date.UTC(1899, 11, 30)) / 86400000);
    return planWeek(p && p.weekFrom && p.weekFrom.iso ? serial - 2 : serial);
  }

  // ---- "Corte Diario" / "Corte Semanal": buttons above each pivot. Personal (this computer only, like
  //   the filters). Corte Diario: in the current week, the requirement (and anything else that has a
  //   date, except the inventories) only counts from today until the end of the week (Friday).
  //   The book keeps the weekly output (what is saved and what the other computers see); the daily one
  //   is drawn only on this page (localView) and the saves send the weekly cells (sharedCellsFor).
  const CORTE_KEY = 'reunion123_pivot_corte';
  const corteId = p => `${App().getWorkbookKey ? App().getWorkbookKey() : ''}:${p.id}`;
  function cortes() { try { return JSON.parse(localStorage.getItem(CORTE_KEY) || '{}') || {}; } catch (e) { return {}; } }
  function corteOf(p) { return cortes()[corteId(p)] === 'diario' ? 'diario' : 'semanal'; }
  function setCorte(p, mode) {
    const all = cortes();
    if (mode === 'diario') all[corteId(p)] = 'diario'; else delete all[corteId(p)];
    try { localStorage.setItem(CORTE_KEY, JSON.stringify(all)); } catch (e) { /* kept for this visit only */ }
  }
  // ---- personal view of each pivot (this computer only, like the sheet filters): page filters, items
  //   unchecked in the filter menus and +/-. The book keeps the shared definition (what the other
  //   computers see); this page draws its own view over it (localView), nothing of it is saved.
  const PERSONAL_KEY = 'reunion123_pivot_personal';
  const PERSONAL_PROPS = ['filters', 'hidden', 'collapsed', 'expanded', 'fieldLayout'];
  // pivots whose field layout (Campos: rows, columns, values, filter fields) is also this computer's own: moving a field
  // there no longer moves the table of the other computers; "Restablecer vista" goes back to the book's layout
  const LAYOUT_PERSONAL = new Set(['pv_weeks_orders']);
  function personals() { try { return JSON.parse(localStorage.getItem(PERSONAL_KEY) || '{}') || {}; } catch (e) { return {}; } }
  function personalOf(p) {
    const own = personals()[corteId(p)] || null;
    // finca COMPRA now arrives as Distribuidor "COMPRA" (it used to be CORTE): a personal filter that picks
    // CORTE also picks COMPRA, once (compraV1), so nothing disappears; unchecking it later is respected
    if (own && !own.compraV1 && Array.isArray(own.filters)) {
      own.compraV1 = true;
      for (const f of own.filters) {
        if (f && f.field === 'Distribuidor' && Array.isArray(f.selected) && f.selected.includes('CORTE') && !f.selected.includes('COMPRA')) f.selected.push('COMPRA');
      }
      savePersonal(p, own);
    }
    return own;
  }
  function savePersonal(p, view) {
    const all = personals();
    all[corteId(p)] = view;
    try { localStorage.setItem(PERSONAL_KEY, JSON.stringify(all)); } catch (e) { /* kept for this visit only */ }
  }
  // the pivot as this computer sees it (layout from the book, filters / +/- of this computer)
  function mineOf(p) {
    const own = personalOf(p);
    if (!own) return p;
    const out = { ...p };
    for (const k of ['hidden', 'collapsed', 'expanded']) if (own[k] !== undefined) out[k] = own[k];
    // this computer's own field layout (LAYOUT_PERSONAL)
    // (fieldLayout, not "layout": that one is the pivot's compact / tabular form)
    const lay = LAYOUT_PERSONAL.has(p.id) && own.fieldLayout;
    if (lay && typeof lay === 'object' && Array.isArray(lay.rows) && Array.isArray(lay.cols) && Array.isArray(lay.values)) {
      out.fieldLayout = lay;
      out.rows = [...(lay.rows || [])];
      out.cols = [...(lay.cols || [])];
      out.values = JSON.parse(JSON.stringify(lay.values || []));
      out.filters = (lay.filters || []).map(field => (p.filters || []).find(f => f.field === field) || { field, selected: null });
    }
    // page filters: the fields are the book's (shared layout) or this computer's, the choice is this computer's
    if (own.filters) out.filters = (out.filters || []).map(f => { const m = own.filters.find(x => x.field === f.field); return m ? { ...f, selected: m.selected } : f; });
    return out;
  }
  // change this computer's view: fn gets a working copy of its filters / hidden items / +/-
  function changePersonal(p, fn) {
    const view = mineOf(p);
    const w = JSON.parse(JSON.stringify(Object.fromEntries(PERSONAL_PROPS.map(k => [k, view[k] === undefined ? null : view[k]]))));
    if (!w.filters) w.filters = [];
    w.compraV1 = true; // personalOf already added COMPRA where it applied: keep what they choose from here on
    fn(w);
    savePersonal(p, w);
  }
  function redrawMine(p) {
    const vp = document.getElementById('spreadsheetViewport');
    const { scrollTop, scrollLeft } = vp;
    const snap = snapCells([p.sheet]);
    try { renderPivot(p); } catch (err) { App().toast(err.message, true); }
    recalcOwn(snap); // only this page: nothing is saved
    vp.scrollTop = scrollTop;
    vp.scrollLeft = scrollLeft;
  }

  function todaySerial() {
    const n = new Date();
    return Math.round((Date.UTC(n.getFullYear(), n.getMonth(), n.getDate()) - Date.UTC(1899, 11, 30)) / 86400000);
  }
  function cutByDay(rec) {
    const status = String(rec.STATUS ?? '').trim().toLowerCase();
    const dist = String(rec.Distribuidor ?? '').trim().toLowerCase();
    if (status.startsWith('inventario') || dist.startsWith('inventario')) return false; // stay as they are
    const d = rec['Fecha Produccion'];
    if (typeof d !== 'number' || !Number.isFinite(d)) return false; // no date: nothing to cut
    const today = todaySerial();
    const day = Math.floor(d);
    return day < today && today - day < 7 && planWeek(day) === planWeek(today);
  }

  // Weeks x FechaProduccion Orders filtered by order (No., customer, description): the flower's row keeps its real
  //   dif (every order and all the supply); only its detail (+) shows what the filtered orders use.
  //   Returns the view without those filters, or null when the flower's row is the filtered one as always
  //   (no such filter, it only leaves out supply, e.g. PRESUPUESTO, or Distribuidor leaves no supply).
  const FLOWER_TOTAL_PIVOTS = new Set(['pv_weeks_orders']);
  const ORDER_FIELDS = ['No.', 'Cust Name', 'Descripcion'];
  function flowerTotalView(p, records) {
    if (!FLOWER_TOTAL_PIVOTS.has(p.id) || !/^flor/i.test(String((p.rows || [])[0] || ''))) return null;
    const only = { hidden: {}, filters: [] };
    for (const f of ORDER_FIELDS) if (((p.hidden || {})[f] || []).length) only.hidden[f] = p.hidden[f];
    only.filters = (p.filters || []).filter(f => f.selected && ORDER_FIELDS.includes(f.field));
    if (!Object.keys(only.hidden).length && !only.filters.length) return null;
    const keeps = recordFilter(only, false);
    const isOrder = rec => String(rec.STATUS ?? '').trim().toLowerCase() === 'requerimiento';
    if (!records.some(rec => isOrder(rec) && !keeps(rec))) return null;
    const wide = {
      ...p,
      hidden: Object.fromEntries(Object.entries(p.hidden || {}).filter(([f]) => !ORDER_FIELDS.includes(f))),
      filters: (p.filters || []).map(f => (ORDER_FIELDS.includes(f.field) ? { ...f, selected: null } : f))
    };
    // Distribuidor with only customers: no supply to compare with, so the row stays the filtered one
    const counts = recordFilter(wide, false);
    return records.some(rec => !isOrder(rec) && counts(rec)) ? wide : null;
  }
  function passesFilters(p, rec, cut) { return recordFilter(p, cut)(rec); }
  // the same for many records: what the pivot keeps / hides is prepared once
  function recordFilter(p, cut) {
    const setOf = list => new Set(list.map(itemKey));
    const include = Object.entries(p.include || {}).map(([field, rule]) => ({ field, values: rule.values ? setOf(rule.values) : null, prefix: rule.prefix ? String(rule.prefix).toUpperCase() : null }));
    const cw = p.weekFrom ? currentWeek(p) : 0;
    const hidden = Object.entries(p.hidden || {}).filter(([, list]) => list && list.length).map(([field, list]) => [field, setOf(list)]);
    const chosen = (p.filters || []).filter(f => f.selected).map(f => [f.field, setOf(f.selected)]);
    return rec => {
    if (cut && cutByDay(rec)) return false;
    // keep only some items of a field: { field: { values: [...] } } or { field: { prefix: 'GALLERIA' } }
    for (const { field, values, prefix } of include) {
      if (!(field in rec)) continue;
      const v = rec[field];
      if (values && !values.has(itemKey(v))) return false;
      if (prefix && !String(v ?? '').trim().toUpperCase().startsWith(prefix)) return false;
    }
    if (p.weekFrom && p.weekFrom.field in rec) {
      // only the current week and the next ones (small numbers right after week 52/53 belong to next year)
      const w = Number(rec[p.weekFrom.field]);
      if (Number.isFinite(w) && w < cw && cw - w < 26) return false;
    }
    for (const [field, set] of hidden) if (field in rec && set.has(itemKey(rec[field]))) return false;
    for (const [field, set] of chosen) if (field in rec && !set.has(itemKey(rec[field]))) return false;
    return true;
    };
  }

  // order of a field's items: explicit sort, else Excel's stored item order (new items at the end), else ascending
  // week field of p.weekFrom: weeks of next year (1, 2, 3... while we are in week 46) go after 52/53,
  // with the same rule as the weekFrom filter (more than 26 weeks behind the current one = next year)
  function weekRank(w, cw) {
    const n = typeof w === 'number' ? w : (/^\s*\d+\s*$/.test(String(w ?? '')) ? Number(w) : null);
    if (n === null) return w;
    return n < cw && cw - n >= 26 ? n + 100 : n;
  }
  function itemSorter(p, field) {
    const dir = (p.sort || {})[field];
    if (p.weekFrom && p.weekFrom.field === field && (!dir || dir === 'ascending' || dir === 'descending') && !(p.order || {})[field]) {
      const cw = currentWeek(p);
      const cmp = (a, b) => compareItems(weekRank(a.value, cw), weekRank(b.value, cw));
      return dir === 'descending' ? (a, b) => cmp(b, a) : cmp;
    }
    if (dir === 'descending') return (a, b) => compareItems(b.value, a.value);
    const order = !dir && (p.order || {})[field];
    if (!order) return (a, b) => compareItems(a.value, b.value);
    const pos = new Map(order.map((v, i) => [itemKey(v), i]));
    const at = v => (pos.has(itemKey(v)) ? pos.get(itemKey(v)) : Infinity);
    return (a, b) => {
      const pa = at(a.value), pb = at(b.value);
      return pa !== pb ? pa - pb : compareItems(a.value, b.value);
    };
  }

  // nested tree of distinct items for a list of fields
  function buildTree(p, records, fields) {
    const root = { children: new Map(), records };
    for (const rec of records) {
      let node = root;
      for (const f of fields) {
        const k = itemKey(rec[f]);
        if (!node.children.has(k)) node.children.set(k, { value: rec[f], children: new Map(), records: [] });
        node = node.children.get(k);
        node.records.push(rec);
      }
    }
    const sortNode = (n, depth) => {
      n.list = [...n.children.values()];
      if (depth < fields.length) n.list.sort(itemSorter(p, fields[depth]));
      n.list.forEach(ch => sortNode(ch, depth + 1));
    };
    sortNode(root, 0);
    return root;
  }

  // an item is collapsed when listed in p.collapsed, or, for fields in p.collapseAll, unless listed in p.expanded
  // date fields (p.dateFields) show as "Mié 28-oct"
  const DIAS = ['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'];
  const MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  function labelOf(p, field, v) {
    if (typeof v === 'number' && (p.dateFields || []).includes(field)) {
      const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
      return `${DIAS[d.getUTCDay()]} ${String(d.getUTCDate()).padStart(2, '0')}-${MESES[d.getUTCMonth()]}`;
    }
    return itemLabel(v);
  }

  const isCollapsed = (p, field, value) => {
    if (p.collapseAll && p.collapseAll[field]) return !((p.expanded || {})[field] || []).some(v => itemKey(v) === itemKey(value));
    return ((p.collapsed || {})[field] || []).some(v => itemKey(v) === itemKey(value));
  };

  // label of a page filter: (Todas), the single visible item, or (Varios elementos)
  function filterLabel(p, f, records) {
    if (f.selected && f.selected.length === 1) return itemLabel(f.selected[0]);
    if (f.selected && f.selected.length > 1) return T.many;
    const hidden = (p.hidden || {})[f.field];
    if (!hidden || !hidden.length) return T.all;
    const hiddenKeys = new Set(hidden.map(itemKey));
    const visible = new Map();
    for (const rec of records) {
      const k = itemKey(rec[f.field]);
      if (!hiddenKeys.has(k) && !visible.has(k)) visible.set(k, rec[f.field]);
      if (visible.size > 1) return T.many;
    }
    return visible.size === 1 ? itemLabel([...visible.values()][0]) : T.many;
  }

  // ---------------------------------------------------------------- layout
  // compact: all row fields in one indented column; outline/tabular: one column per row field
  // Reunion view (Probando): the records as it counts them — one inventory only, inventory on today, the plan's
  // weekly cut on its Saturday. Used by the table and by its desglose panel, so both count the same
  function reunionRecords(p, data) {
    // Reunion view: only ONE inventory (both are taken as today's stock, together they would count twice). The
    // Distribuidor filter lets pick only one of them; with both in (e.g. (Todas)) Inventario counts, not Viernes
    if (ONE_INV_PIVOTS.has(p.id)) {
      const distOf = rec => String(rec.Distribuidor ?? '').trim().toUpperCase();
      if (data.some(rec => distOf(rec) === 'INVENTARIO') && data.some(rec => distOf(rec) === 'INVENTARIO VIERNES')) {
        data = data.filter(rec => distOf(rec) !== 'INVENTARIO VIERNES');
      }
    }
    // Reunion view: the inventory is today's stock, so its rows count on TODAY (week and day), not on the day it
    // was counted (else Corte Diario still showed that past day's column, empty). Copies: the source stays as is.
    if (REUNION_PIVOTS.has(p.id) && (p.cols || [])[1] === 'Fecha Produccion') {
      const t = todaySerial();
      data = data.map(rec => (String(rec.STATUS ?? '').trim().toLowerCase().startsWith('inventario') && typeof rec['Fecha Produccion'] === 'number' && Math.floor(rec['Fecha Produccion']) < t
        ? { ...rec, 'Fecha Produccion': t, [(p.cols || [])[0]]: (p.cols || [])[0] === 'Semana Prod' ? planWeek(t) : rec[(p.cols || [])[0]] } : rec));
      // the plan's cut captured by week (no day) counts on the SATURDAY of its week, until it is captured by day
      // (instead of a "(en blanco)" column after Friday)
      const sat0 = t - (((t % 7) + 7) % 7); // serial % 7: 0 = Saturday
      const satOfWeek = new Map();
      const saturdayOf = w => {
        if (!satOfWeek.has(w)) {
          let found = null;
          for (let k = 0; k < 60 && found === null; k++) if (planWeek(sat0 + 7 * k) === w) found = sat0 + 7 * k;
          satOfWeek.set(w, found);
        }
        return satOfWeek.get(w);
      };
      data = data.map(rec => {
        if (String(rec.STATUS ?? '').trim().toLowerCase() !== 'proyeccion' || typeof rec['Fecha Produccion'] === 'number') return rec;
        const w = Number(rec['Semana Prod']);
        const sat = Number.isFinite(w) ? saturdayOf(w) : null;
        return sat === null ? rec : { ...rec, 'Fecha Produccion': sat };
      });
    }
    return data;
  }
  function computeGrid(p, cut) {
    const { fields, records } = readSource(p);
    const data = reunionRecords(p, records.filter(recordFilter(p, cut)));
    const rowFields = (p.rows || []).filter(f => f !== VALUES && fields.includes(f));
    const colFields = (p.cols || []).filter(f => f !== VALUES && fields.includes(f));
    const values = (p.values || []).filter(v => fields.includes(v.field));
    const layout = p.layout || 'compact';
    const compact = layout === 'compact';
    const tabular = layout === 'tabular';
    const valuesInRows = (p.rows || []).includes(VALUES) && values.length > 1 && compact;
    const lab = compact ? 1 : Math.max(1, rowFields.length); // columns used by row labels
    const grid = []; // rows of {v, s}
    const put = (r, c, v, s, toggle) => { (grid[r] = grid[r] || [])[c] = toggle ? { v, s, toggle } : { v, s }; };
    const indentStyle = (base, depth) => (depth ? { ...base, indent: depth } : { ...base });

    // ---- filters block (above the table)
    let r0 = 0;
    for (const f of p.filters || []) {
      put(r0, 0, f.field, STYLE.filterLabel);
      put(r0, 1, filterLabel(p, f, records), STYLE.item, { kind: 'filter', axis: 'filters', field: f.field });
      r0++;
    }
    if ((p.filters || []).length) r0++; // blank row between filters and table
    const tableTop = r0;

    // ---- column axis: leaves = combinations of col items (+ values level)
    const colTree = buildTree(p, data, colFields);
    const colLeaves = [];
    const walkCols = (node, path) => {
      if (!node.list.length || path.length === colFields.length) { colLeaves.push({ path, records: node.records }); return; }
      const depth = path.length;
      node.list.forEach(ch => {
        const childPath = path.concat([ch.value]);
        const parent = depth < colFields.length - 1;
        if (parent && isCollapsed(p, colFields[depth], ch.value)) { colLeaves.push({ path: childPath, records: ch.records, collapsed: true }); return; }
        walkCols(ch, childPath);
        if (parent) colLeaves.push({ path: childPath, records: ch.records, subtotal: true }); // "Total 44"
      });
    };
    if (colFields.length) walkCols(colTree, []); else colLeaves.push({ path: [], records: data });
    const valueList = values.length ? values : [];
    const multiValuesCols = !valuesInRows && valueList.length > 1;
    const showGrandCol = colFields.length > 0 && p.grandCols !== false;
    // Reunion view in columns (REUNION_PIVOTS, like the Reunion sheet): each day of an opened week, and its
    // "Total NN", is 7 columns Inv · Min · Cor · Comp · Bot · Req · Fal; a closed week and the grand total keep one (dif)
    const reuCols = REUNION_PIVOTS.has(p.id) && compact && colFields.length >= 2 && valueList.length === 1 && !valuesInRows;
    // Comp = the bought flower (Distribuidor COMPRA), apart from Cor (CORTE); Fal counts both, Bot only the cut (Cor)
    const REU_KEYS = [['inv', 'Inv'], ['min', 'Min'], ['cor', 'Cor'], ['comp', 'Comp'], ['bot', 'Bot'], ['req', 'Req'], ['fal', 'Fal']];
    // the day the balance starts (today, or the first day after it): as in Reunion, Inv (whole inventory),
    // Min and Inv.Dispo (Inv - Min)
    const REU_KEYS_START = [['invraw', 'Inv'], ['min', 'Min'], ['inv', 'Inv.Dispo'], ['cor', 'Cor'], ['comp', 'Comp'], ['bot', 'Bot'], ['req', 'Req'], ['fal', 'Fal']];
    let reuStartKey = null;
    if (reuCols) {
      const t = todaySerial();
      let best = null;
      for (const wk of colTree.list) for (const d of wk.list) {
        if (typeof d.value === 'number' && Math.floor(d.value) >= t && (!best || d.value < best.v)) best = { v: d.value, k: `${itemKey(wk.value)}|${itemKey(d.value)}` };
      }
      reuStartKey = best && best.k;
    }

    const headerRows = colFields.length + ((multiValuesCols || reuCols) && colFields.length ? 1 : 0) + 1;
    const columns = []; // [{ leaf, value }]
    for (const leaf of colLeaves) {
      if (reuCols && (leaf.subtotal || (leaf.path && leaf.path.length === 2))) (leaf.path.length === 2 && `${itemKey(leaf.path[0])}|${itemKey(leaf.path[1])}` === reuStartKey ? REU_KEYS_START : REU_KEYS).forEach(([measure, mname]) => columns.push({ leaf, value: valueList[0], measure, mname, group: true }));
      else if (valuesInRows || !valueList.length) columns.push({ leaf, value: valueList[0] || null });
      else valueList.forEach(v => columns.push({ leaf, value: v }));
    }
    if (showGrandCol) {
      if (valuesInRows || valueList.length <= 1) columns.push({ leaf: { path: null, records: data }, value: valueList[0] || null, grand: true });
      else valueList.forEach(v => columns.push({ leaf: { path: null, records: data }, value: v, grand: true }));
    }
    const rowHeader = rr => {
      if (compact || !rowFields.length) put(rr, 0, T.rowLabels, STYLE.header, rowFields.length ? { kind: 'filter', axis: 'rows' } : null);
      else rowFields.forEach((f, i) => put(rr, i, f, STYLE.header));
    };

    if (colFields.length) {
      put(tableTop, 0, valueList.length === 1 ? valueList[0].name : '', STYLE.header);
      for (let c = 1; c < lab; c++) put(tableTop, c, '', STYLE.header);
      put(tableTop, lab, compact ? T.colLabels : colFields[0], STYLE.header, { kind: 'filter', axis: 'cols' });
      for (let c = lab + 1; c < lab + columns.length; c++) put(tableTop, c, '', STYLE.header);
      colFields.forEach((f, level) => {
        const rr = tableTop + 1 + level;
        if (level === colFields.length - 1 && !multiValuesCols && !reuCols) rowHeader(rr);
        else for (let c = 0; c < lab; c++) put(rr, c, '', STYLE.header);
        let prev = null;
        columns.forEach((col, i) => {
          if (col.grand) { put(rr, lab + i, level === 0 ? (multiValuesCols ? `${T.total} ${col.value.name}` : T.grand) : '', STYLE.header); return; }
          const path = col.leaf.path;
          if (level >= path.length) { put(rr, lab + i, '', STYLE.header); prev = null; return; }
          if (col.leaf.subtotal && level === path.length - 1) {
            const same = i > 0 && columns[i - 1].leaf === col.leaf; // its 6 columns: the label once
            put(rr, lab + i, same ? '' : `${T.total} ${labelOf(p, colFields[level], path[level])}`, STYLE.header); prev = null; return;
          }
          const key = path.slice(0, level + 1).map(itemKey).join('|');
          const isParentLevel = level < colFields.length - 1;
          const show = key !== prev || (!multiValuesCols && !reuCols && !isParentLevel);
          const toggle = show && isParentLevel && !col.leaf.subtotal
            ? { axis: 'col', field: colFields[level], value: path[level], open: !col.leaf.collapsed }
            : null;
          put(rr, lab + i, show ? labelOf(p, colFields[level], path[level]) : '', STYLE.header, toggle);
          prev = key;
        });
      });
      if (multiValuesCols || reuCols) {
        const rr = tableTop + headerRows - 1;
        rowHeader(rr);
        if (reuCols) columns.forEach((col, i) => put(rr, lab + i, col.group ? col.mname : '', STYLE.header));
        else columns.forEach((col, i) => put(rr, lab + i, col.grand ? '' : col.value.name, STYLE.header));
      }
    } else {
      if (rowFields.length || !valueList.length) rowHeader(tableTop);
      else put(tableTop, 0, '', STYLE.header);
      columns.forEach((col, i) => put(tableTop, lab + i, col.value ? col.value.name : '', STYLE.header));
    }

    // ---- body rows
    let rr = tableTop + headerRows;
    // the records of a row split by column once, instead of going through all of them again for each column
    const splits = new WeakMap(); // records -> [Map(path -> records) for 1 column field, for 2...]
    const inColumn = (records, path) => {
      if (!path.length) return records;
      let levels = splits.get(records);
      if (!levels) splits.set(records, levels = []);
      let split = levels[path.length];
      if (!split) {
        split = levels[path.length] = new Map();
        for (const rec of records) {
          let k = '';
          for (let i = 0; i < path.length; i++) k += itemKey(rec[colFields[i]]) + '\u0001';
          const list = split.get(k);
          if (list) list.push(rec); else split.set(k, [rec]);
        }
      }
      let k = '';
      for (const x of path) k += itemKey(x) + '\u0001';
      return split.get(k) || [];
    };
    const cellValue = (records, col, v = col.value) => {
      if (!v) return null;
      const subset = col.grand || !colFields.length ? records : inColumn(records, col.leaf.path);
      return aggregate(v.agg, subset.map(rec => rec[v.field] ?? null));
    };
    // style of a day's 6 columns (Reunion view): Req light orange, Fal bold, the rest grey italics
    const reuColStyle = (col, base) => (col.measure === 'req' ? { ...base, italic: true, bg: '#fce4d6', color: '#974706' }
      : col.measure === 'fal' ? { ...base, bold: true } : { ...base, italic: true, color: '#475569' });
    const emitValues = (records, style) => {
      if (!valueList.length) return;
      columns.forEach((col, i) => {
        if (!col.group) { put(rr, lab + i, cellValue(records, col), style); return; }
        // rows without their own balance (customers, orders, CORTE and its colour): what they ask for in Req,
        // and what was cut / bought in Cor / Comp (only to inform: no Inv / Fal)
        const subset = inColumn(records, col.leaf.path);
        let req = 0, cor = 0, comp = 0;
        for (const rec of subset) {
          if (isReq(rec)) req += Number(rec['Total de tallos 2']) || 0;
          else if (isInv(rec)) continue;
          else if (String(rec.Distribuidor ?? '').trim().toUpperCase() === 'COMPRA') comp += Number(rec['Total Tallos 1']) || 0;
          else cor += Number(rec['Total Tallos 1']) || 0;
        }
        const v = { req, cor, comp }[col.measure];
        put(rr, lab + i, v ? Math.round(v) : null, reuColStyle(col, style));
      });
    };
    const rowTree = buildTree(p, data, rowFields);
    // filtered by order: the records of each flower shown, with all its orders, in the weeks shown
    const wide = colFields.length && rowFields.length > 1 && compact && !valuesInRows ? flowerTotalView(p, records) : null;
    const wideByFlower = new Map();
    const wideAll = [];
    if (wide) {
      const flowers = new Set(rowTree.list.map(ch => itemKey(ch.value)));
      const weeks = new Set(colTree.list.map(wk => itemKey(wk.value)));
      for (const rec of reunionRecords(wide, records.filter(recordFilter(wide, cut)))) {
        const k = itemKey(rec[rowFields[0]]);
        if (!flowers.has(k) || !weeks.has(itemKey(rec[colFields[0]]))) continue;
        if (!wideByFlower.has(k)) wideByFlower.set(k, []);
        wideByFlower.get(k).push(rec);
        wideAll.push(rec);
      }
    }

    // remanente: weeks (first column field) of this first-level row whose negative total is covered by
    // the previous consecutive week's positive total; its negative cells get cell.orange
    const carry = CARRY_PIVOTS.has(p.id) && colFields.length && valueList.length === 1 && !valuesInRows;
    const weekNum = w => (typeof w === 'number' ? w : (/^\s*\d+\s*$/.test(String(w ?? '')) ? Number(w) : null));
    const consecutive = (a, b) => a !== null && b !== null && (b === a + 1 || (b === 1 && a >= 52));
    const markCarry = (records, row) => {
      if (!carry || !grid[row]) return;
      const v = valueList[0];
      const covered = new Set();
      let prev = null;
      for (const wk of colTree.list) {
        const total = aggregate(v.agg, inColumn(records, [wk.value]).map(rec => rec[v.field] ?? null));
        const n = weekNum(wk.value);
        if (typeof total === 'number' && total < 0 && prev && consecutive(prev.n, n) && prev.total > 0 && prev.total + total >= 0) covered.add(itemKey(wk.value));
        prev = { n, total: typeof total === 'number' ? total : 0 };
      }
      if (!covered.size) return;
      columns.forEach((col, i) => {
        const cell = grid[row][lab + i];
        if (!col.grand && col.leaf.path && col.leaf.path.length && covered.has(itemKey(col.leaf.path[0])) && cell && typeof cell.v === 'number' && cell.v < 0) cell.orange = true;
      });
    };

    // Reunion view (REUNION_PIVOTS): day by day balance of a set of records over the columns' weeks and days
    const reunion = REUNION_PIVOTS.has(p.id) && compact && colFields.length && valueList.length === 1 && !valuesInRows;
    const reuStyle = { italic: true, color: '#475569' };
    const isReq = rec => String(rec.STATUS ?? '').trim().toLowerCase() === 'requerimiento';
    const isInv = rec => String(rec.STATUS ?? '').trim().toLowerCase().startsWith('inventario');
    // Reunion's Min (Append sheet's reunionMin, by flower name): taken off today's inventory, like Inv.Dispo
    const reuMins = (wb().sheets[p.source.sheet] || {}).reunionMin || {};
    const reuMinOf = flor => Number(reuMins[String(flor ?? '').toUpperCase().replace(/\s+/g, ' ').trim()]) || 0;
    const reuSeries = (records, min = 0) => {
      const dayField = colFields[1];
      const buckets = new Map(); // week|day -> { inv, cor, req }
      for (const rec of records) {
        const k = `${itemKey(rec[colFields[0]])}|${dayField ? itemKey(rec[dayField]) : ''}`;
        const b = buckets.get(k) || { inv: 0, cor: 0, comp: 0, req: 0, counted: false };
        if (isReq(rec)) b.req += Number(rec['Total de tallos 2']) || 0;
        else if (isInv(rec)) { b.inv += Number(rec['Total Tallos 1']) || 0; b.counted = true; }
        else if (String(rec.Distribuidor ?? '').trim().toUpperCase() === 'COMPRA') b.comp += Number(rec['Total Tallos 1']) || 0;
        else b.cor += Number(rec['Total Tallos 1']) || 0;
        buckets.set(k, b);
      }
      const day = {}, week = {}, total = { inv: null, cor: 0, comp: 0, req: 0, bot: 0, fal: 0 };
      let carryBal = 0;
      // as in Reunion: the inventory is the stock at the start of TODAY (the first day from today on);
      // the days before today only show what they had
      let stock = 0, counted = false;
      for (const b of buckets.values()) if (b.counted) { stock += b.inv; counted = true; }
      const today = todaySerial();
      let started = false;
      for (const wk of colTree.list) {
        const wkKey = itemKey(wk.value);
        // the plan's lines without a day count at the start of the week
        const days = dayField ? [...wk.list].sort((a, b) => (itemKey(a.value) === '\u0000blank' ? -1 : itemKey(b.value) === '\u0000blank' ? 1 : 0)) : [{ value: undefined }];
        const w = { inv: null, cor: 0, comp: 0, req: 0, bot: 0, fal: 0 };
        // the balance carries on from day to day across the weeks too, as in Reunion
        for (const d of days) {
          const k = `${wkKey}|${dayField ? itemKey(d.value) : ''}`;
          const b = buckets.get(k) || { inv: 0, cor: 0, comp: 0, req: 0, counted: false };
          const dv = dayField ? d.value : null;
          let inv = carryBal, dayMin = null;
          // today: Inv = the inventory and Min is set aside (Reunion's Inv / Min / Inv.Dispo); no inventory
          // counted for this flower: it starts at 0
          // (Inv shows Inv.Dispo = inventory - Min; the Min row shows what was set aside)
          if (!started && typeof dv === 'number' && Math.floor(dv) >= today) { inv = stock - min; dayMin = min; started = true; }
          // days before today: only what they had (Cor, Req); no Inv / Fal, the balance starts today
          if (!started && typeof dv === 'number') {
            // (not added to the week's totals: they add up from today, so Inv + Cor - Req = Fal)
            day[k] = { inv: null, cor: b.cor, comp: b.comp, bot: b.cor / 100, req: b.req, fal: null };
            continue;
          }
          const fal = inv + b.cor + b.comp - b.req;
          day[k] = { inv, invraw: dayMin !== null ? stock : null, min: dayMin, cor: b.cor, comp: b.comp, bot: b.cor / 100, req: b.req, fal };
          if (w.inv === null) w.inv = inv;
          if (total.inv === null) total.inv = inv;
          if (dayMin !== null) { w.min = dayMin; total.min = dayMin; }
          w.cor += b.cor; w.comp += b.comp; w.req += b.req; w.fal = fal;
          carryBal = fal;
        }
        w.bot = w.cor / 100;
        if (w.inv === null) w.fal = null; // a week entirely before today
        week[wkKey] = w;
        total.cor += w.cor; total.comp += w.comp; total.req += w.req; if (w.fal !== null) total.fal = w.fal;
      }
      total.bot = total.cor / 100;
      return { day, week, total };
    };
    const reuValue = (s, col, key) => {
      let o;
      if (col.grand || !col.leaf.path || !col.leaf.path.length) o = s.total;
      else if (col.leaf.path.length === 1) o = s.week[itemKey(col.leaf.path[0])];
      else o = s.day[`${itemKey(col.leaf.path[0])}|${itemKey(col.leaf.path[1])}`];
      if (!o) return null;
      const v = o[key];
      if (v === null || v === undefined) return null;
      if ((key === 'cor' || key === 'comp' || key === 'req' || key === 'bot' || key === 'min') && !v) return null; // nothing that day: blank, like an empty cell
      return key === 'bot' ? Math.round(v * 10) / 10 : Math.round(v);
    };
    // the 6 columns of each opened day / week total with this balance (Fal positive: green)
    const reuFillCols = (row, s, base, minName) => columns.forEach((col, i) => {
      if (!col.group) return;
      const v = reuValue(s, col, col.measure);
      put(row, lab + i, v, reuColStyle(col, base));
      // Min of a flower / product: double click types it (saved in the "Productos" sheet, see minState)
      if (minName && col.measure === 'min') grid[row][lab + i].minEdit = minName;
      if (col.measure === 'fal' && typeof v === 'number' && v > 0) grid[row][lab + i].green = true;
    });
    const reuFill = (row, s, key, style) => columns.forEach((col, i) => {
      const v = reuValue(s, col, key);
      if (style) put(row, lab + i, v, style);
      else if (grid[row] && grid[row][lab + i]) grid[row][lab + i].v = v;
      else put(row, lab + i, v, STYLE.subtotal);
      if (style && key === 'fal' && typeof v === 'number' && v > 0) grid[row][lab + i].green = true; // Fal positivo: verde (solo el renglón Fal)
    });

    // compact / outline: the parent row carries its subtotal, children follow
    // simulación (sim.js): debajo de cada renglón abierto con +, un renglón por orden simulada / quitada / cambiada
    // con lo que esa orden suma o resta (sus filas del Append simulado menos las del Append sin simulación)
    const simInfo = window.MauriSim && window.MauriSim.pivotOrderInfo ? window.MauriSim.pivotOrderInfo() : null;
    const pathStack = [];
    let simBaseRecs = null;
    const negRec = rec => {
      const out = { ...rec };
      for (const k of Object.keys(out)) if (typeof out[k] === 'number' && k !== 'Fecha Produccion' && k !== 'Load Date' && !/^semana/i.test(k)) out[k] = -out[k];
      return out;
    };
    const simExtras = (records, depth) => {
      if (!simInfo) return [];
      const noOf = rec => String(rec['No.'] ?? '').trim();
      const groups = new Map();
      const add = (no, rec) => { if (!groups.has(no)) groups.set(no, []); groups.get(no).push(rec); };
      for (const rec of records) if (simInfo.affected.has(noOf(rec))) add(noOf(rec), rec);
      if (!simBaseRecs) simBaseRecs = recordsFromSheet(p, simInfo.baseSheet).records.filter(rec => simInfo.affected.has(noOf(rec)) && passesFilters(p, rec, cut));
      for (const rec of simBaseRecs) {
        let ok = true;
        for (let i = 0; i <= depth && ok; i++) ok = itemKey(rec[rowFields[i]]) === itemKey(pathStack[i]);
        if (ok) add(noOf(rec), negRec(rec));
      }
      // sin renglón cuando esa orden no mueve los valores de esta tabla (ej. producción en una tabla de pedidos)
      const fieldsShown = new Set(valueList.map(v => v.field));
      if (reuCols) { fieldsShown.add('Total de tallos 2'); fieldsShown.add('Total Tallos 1'); }
      const moves = recs => [...fieldsShown].some(f => {
        const by = new Map(); // por columna (una orden movida de semana suma 0 en total pero no en cada semana)
        for (const rec of recs) { const k = colFields.length ? itemKey(rec[colFields[0]]) : ''; by.set(k, (by.get(k) || 0) + (Number(rec[f]) || 0)); }
        return [...by.values()].some(x => Math.round(x) !== 0);
      });
      return [...groups.entries()].filter(([, recs]) => moves(recs)).sort((a, b) => a[0].localeCompare(b[0])).map(([no, recs]) => ({ label: `↳ ${simInfo.affected.get(no)}`, records: recs }));
    };
    const walkTree = (node, depth) => {
      for (const ch of node.list) {
        pathStack[depth] = ch.value;
        pathStack.length = depth + 1;
        const isLeaf = depth === rowFields.length - 1;
        const open = !isLeaf && !isCollapsed(p, rowFields[depth], ch.value);
        const style = isLeaf ? { ...STYLE.item } : { ...STYLE.subtotal };
        const label = labelOf(p, rowFields[depth], ch.value);
        const toggle = isLeaf ? null : { axis: 'row', field: rowFields[depth], value: ch.value, open };
        if (compact) put(rr, 0, label, indentStyle(style, depth), toggle);
        else put(rr, depth, label, style, toggle);
        if (valuesInRows) {
          rr++;
          valueList.forEach(v => {
            put(rr, 0, v.name, indentStyle(STYLE.item, depth + 1));
            columns.forEach((col, i) => put(rr, lab + i, cellValue(ch.records, col, v), STYLE.item));
            rr++;
          });
        } else {
          const own = (wide && depth === 0 && wideByFlower.get(itemKey(ch.value))) || ch.records;
          emitValues(own, style);
          if (depth === 0) markCarry(own, rr);
          if (depth === 0 && PANEL_PIVOTS.has(p.id) && colFields.length && grid[rr]) {
            columns.forEach((col, i) => {
              const cell = grid[rr][lab + i];
              if (cell && !col.grand && col.leaf.path && col.leaf.path.length) cell.info = { flor: ch.value, week: col.leaf.path[0] };
            });
          }
          // Reunion view: the flower's row shows Fal, then its Inv / Cor / Bot / Req rows
          // the flower (first level) and, when the next level is Flor 123, each product (as Reunion's rows)
          const reuLevel = reunion && (depth === 0 || (depth === 1 && rowFields[1] === 'Flor 123'));
          // (a product named just like its flower must not take the whole flower's Min)
          const sameAsFlower = depth === 1 && String(ch.value ?? '').replace(/\s+/g, ' ').trim().toUpperCase() === String(node.value ?? '').replace(/\s+/g, ' ').trim().toUpperCase();
          const s = reuLevel ? reuSeries(ch.records, sameAsFlower ? 0 : reuMinOf(ch.value)) : null;
          // (a closed week keeps the table's value, "Suma de dif", as in Orders; an opened day gets its 6 columns)
          if (s && reuCols) reuFillCols(rr, s, style, sameAsFlower ? null : ch.value);
          // desglose of an opened day / week total too (flower and product rows): what makes that number, with its
          // grades — Inv: the inventory (only where the stock starts), Cor / Bot: the cut, Comp: the purchase, Req: the
          // orders, Fal: all of it. Min and the carried Inv of the next days have none
          if (s && reuCols && PANEL_PIVOTS.has(p.id)) {
            columns.forEach((col, i) => {
              const cell = col.group && !col.grand && grid[rr] && grid[rr][lab + i];
              const path = (col.leaf && col.leaf.path) || [];
              if (!cell || !path.length || col.measure === 'min') return;
              const start = path.length === 2 && `${itemKey(path[0])}|${itemKey(path[1])}` === reuStartKey;
              if (col.measure === 'inv' && path.length === 2 && !start) return;
              cell.info = { flor: depth === 0 ? ch.value : node.value, product: depth === 1 ? ch.value : undefined,
                week: path[0], day: path.length === 2 ? path[1] : undefined, measure: col.measure, mname: col.mname };
            });
          }
          rr++;
        }
        if (simInfo && depth >= 1 && !open && !valuesInRows && !rowFields.slice(0, depth + 1).includes('No.')) { // (con No. abierto la orden ya sale como renglón)
          for (const x of simExtras(ch.records, depth)) {
            put(rr, 0, x.label, indentStyle({ ...STYLE.item, italic: true }, depth + 1));
            emitValues(x.records, { ...STYLE.item, italic: true });
            rr++;
          }
        }
        const blockTop = rr - 1; // (the flower's row: rr already moved past it)
        if (open) walkTree(ch, depth + 1);
        // Reunion view: an opened flower is boxed — thick line above it and below its last product
        if (reuCols && depth === 0 && open && !valuesInRows) {
          const width = lab + columns.length;
          for (let c = 0; c < width; c++) {
            for (const [r, side] of [[blockTop, 'top'], [rr - 1, 'bottom']]) {
              if (!grid[r] || !grid[r][c]) put(r, c, null, {});
              const cell = grid[r][c];
              cell.s = { ...(cell.s || {}), border: { ...((cell.s && cell.s.border) || {}), [side]: 'thick' } };
            }
          }
        }
      }
    };
    // tabular: the first child shares its parent's row, a "Total X" row closes each group
    const walkTabular = (node, depth) => {
      for (const ch of node.list) {
        const isLeaf = depth === rowFields.length - 1;
        const open = !isLeaf && !isCollapsed(p, rowFields[depth], ch.value);
        put(rr, depth, itemLabel(ch.value), STYLE.item);
        if (!open) { emitValues(ch.records, isLeaf ? STYLE.item : STYLE.subtotal); rr++; continue; }
        walkTabular(ch, depth + 1);
        put(rr, depth, `${T.total} ${itemLabel(ch.value)}`, STYLE.subtotal);
        for (let c = depth + 1; c < lab; c++) put(rr, c, '', STYLE.subtotal);
        emitValues(ch.records, STYLE.subtotal);
        rr++;
      }
    };
    // flat (tabular): one row per combination, every label on its row, no "Total X" rows (like a list)
    const walkFlat = (node, depth, labels) => {
      for (const ch of node.list) {
        const next = labels.concat([ch.value]);
        if (depth < rowFields.length - 1) { walkFlat(ch, depth + 1, next); continue; }
        next.forEach((v, i) => put(rr, i, v === null || v === undefined ? '' : v, STYLE.item));
        emitValues(ch.records, STYLE.item);
        rr++;
      }
    };
    if (rowFields.length && tabular && p.flat) walkFlat(rowTree, 0, []);
    else if (rowFields.length) (tabular ? walkTabular : walkTree)(rowTree, 0);
    else if (valueList.length) { put(rr, 0, '', STYLE.item); emitValues(data, STYLE.item); rr++; }

    // grand total row
    if (p.grandRows !== false && (rowFields.length || !valueList.length)) {
      put(rr, 0, T.grand, STYLE.grand);
      for (let c = 1; c < lab; c++) put(rr, c, '', STYLE.grand);
      if (!valuesInRows && valueList.length) {
        columns.forEach((col, i) => put(rr, lab + i, col.group ? null : cellValue(wide ? wideAll : data, col), STYLE.grand));
        if (reuCols) reuFillCols(rr, reuSeries(data, rowTree.list.reduce((t, ch) => t + reuMinOf(ch.value), 0)), STYLE.grand);
      }
      else columns.forEach((_, i) => put(rr, lab + i, '', STYLE.grand));
      rr++;
    }
    if (!rowFields.length && !colFields.length && !valueList.length) {
      grid.length = 0;
      put(0, 0, 'Para generar un informe, elija los campos', { italic: true, color: '#64748b' });
      put(1, 0, 'de la lista de campos de la tabla dinámica.', { italic: true, color: '#64748b' });
      return { grid, tableTop: 0, fields };
    }
    // Reunion view: with a week opened, its "Total NN" column in light blue so it is not taken for a day
    // (cells that already have a colour — Req row, red / green values — keep theirs)
    // Reunion view in columns: each opened day is a block — thick line on its left (every row), its header in
    // alternating green / yellow, its body in alternating white / light grey; the week's Total block in blue.
    // Cells that already have a colour (Req, red / green values) keep it.
    if (reunion && reuCols) {
      const HEAD = ['#e2efda', '#fff2cc'], BODY = [null, '#f5f5f5'];
      let g = -1, prevLeaf = null;
      columns.forEach((col, i) => {
        if (!col.group) { prevLeaf = null; return; }
        const first = col.leaf !== prevLeaf;
        prevLeaf = col.leaf;
        const isTotal = !!col.leaf.subtotal;
        if (first && !isTotal) g++;
        const head = isTotal ? '#bdd7ee' : HEAD[g % 2];
        const body = isTotal ? '#ddebf7' : BODY[g % 2];
        for (let r = tableTop + 1; r < rr; r++) {
          if (!grid[r] || !grid[r][lab + i]) put(r, lab + i, null, {});
          const cell = grid[r][lab + i];
          const s = { ...(cell.s || {}) };
          if (r < tableTop + headerRows) {
            s.bg = head; s.bold = true;
            if (r === tableTop + headerRows - 1) s.align = 'center'; // Inv · Min · Cor · Bot · Req · Fal
          } else if (body && !s.bg) s.bg = body;
          if (first) s.border = { ...(s.border || {}), left: 'thick' };
          // the last column of the opened week closes the blocks (before the next, closed, week)
          const next = columns[i + 1];
          if (!next || !next.group) s.border = { ...(s.border || {}), right: 'thick' };
          cell.s = s;
        }
      });
    }
    return { grid, tableTop, fields };
  }

  // what this page draws instead of the shared output: { [pivot id]: { sheetObj, stash, area, location, anchor, toggles } }
  const localView = {};
  const viewOf = p => {
    const lv = localView[p.id];
    if (!lv || wb().sheets[p.sheet] !== lv.sheetObj) return p;
    return { ...mineOf(p), area: lv.area, location: lv.location, anchor: lv.anchor, toggles: lv.toggles };
  };
  // cells as the book has them (weekly output) where this page shows its daily output: { coord: cell | null }
  function sharedCellsFor(sheet) {
    let out = null;
    for (const lv of Object.values(localView)) {
      // same sheet even if its object was replaced (undo / redo): its personal cells must not be saved as shared
      if (lv.sheetObj === sheet) { out = Object.assign(out || {}, lv.stash); continue; }
      if (!(lv.sheetName && wb() && wb().sheets[lv.sheetName] === sheet)) continue;
      // replaced object: only take away the personal-only cells (never put back older shared values)
      for (const [coord, cell] of Object.entries(lv.stash)) if (cell === null) (out = out || {})[coord] = null;
    }
    return out;
  }
  // sim.js: avisa qué hojas de tablas dinámicas se volvieron a dibujar (+/-, filtros, Corte Diario...) para
  // volver a marcar los cambios de la simulación; lo que dibuja sim.js mismo va en silencio (quiet)
  let quietDepth = 0, renderedSheets = null;
  function renderPivot(p) {
    renderPivotCore(p);
    if (quietDepth) return;
    if (!renderedSheets) {
      renderedSheets = new Set();
      setTimeout(() => { const names = [...renderedSheets]; renderedSheets = null; window.dispatchEvent(new CustomEvent('mauri:pivot-rendered', { detail: { sheets: names } })); }, 0);
    }
    renderedSheets.add(p.sheet);
  }
  function quiet(fn) { quietDepth++; try { return fn(); } finally { quietDepth--; } }
  // dibuja otra vez (sin avisar) las tablas de esas hojas con el origen que tenga el libro en este momento
  function renderSheetsQuiet(names, raw) {
    return quiet(() => {
      const snap = snapCells(names);
      rawSource = !!raw;
      try {
        dropSourceCache();
        for (const p of pivots()) if (names.includes(p.sheet) && wb().sheets[p.sheet]) { try { renderPivotCore(p); } catch (err) { console.error('Tabla dinámica', p.name, err); } }
      } finally { rawSource = false; }
      dropSourceCache();
      recalcOwn(snap);
    });
  }
  function renderPivotCore(p) {
    const sheet = wb().sheets[p.sheet];
    if (!sheet) return;
    // this computer's previous view goes away first (it may have been bigger than the shared output,
    // e.g. a flower opened with + and closed again: its rows must not stay below the table)
    const prev = localView[p.id];
    // also when the sheet object was replaced (undo / redo bring back a copy taken while this page showed its
    // own view): that copy still holds the personal rows / columns, and without this they stayed as shared
    // cells below or beside the table. The shared output is written again right after, so nothing is lost.
    if (prev) {
      const same = prev.sheetObj === sheet; // replaced object: only the personal-only cells are taken away
      for (const [coord, cell] of Object.entries(prev.stash)) {
        if (cell === null) delete sheet.cells[coord]; else if (same) sheet.cells[coord] = cell;
      }
    }
    delete localView[p.id];
    writePivot(p, false);
    const cut = corteOf(p) === 'diario';
    if (!cut && !personalOf(p)) { delete localView[p.id]; return; }
    const shared = { area: p.area, location: p.location, anchor: p.anchor, toggles: p.toggles, pivotAreas: sheet.pivotAreas };
    const sharedArea = parseRange(p.area);
    const before = {};
    if (sharedArea) {
      for (let r = sharedArea.r1; r <= sharedArea.r2; r++) {
        for (let c = sharedArea.c1; c <= sharedArea.c2; c++) {
          const coord = `${indexToCol(c)}${r}`;
          if (sheet.cells[coord] !== undefined) before[coord] = sheet.cells[coord];
        }
      }
    }
    const eff = { ...mineOf(p) }; // this computer's filters / +/- (a copy: the book's pivot is not changed)
    writePivot(eff, cut);
    const mine = parseRange(eff.area);
    const stash = {};
    for (const a of [sharedArea, mine]) {
      if (!a) continue;
      for (let r = a.r1; r <= a.r2; r++) {
        for (let c = a.c1; c <= a.c2; c++) {
          const coord = `${indexToCol(c)}${r}`;
          stash[coord] = before[coord] !== undefined ? before[coord] : null;
        }
      }
    }
    localView[p.id] = { sheetObj: sheet, sheetName: p.sheet, stash, area: eff.area, location: eff.location, anchor: eff.anchor, toggles: eff.toggles };
    // the pivot as the book describes it stays the shared one (it is saved with the book)
    Object.assign(p, { area: shared.area, location: shared.location, anchor: shared.anchor, toggles: shared.toggles });
    sheet.pivotAreas = shared.pivotAreas;
  }
  // another computer's weekly output arrived over this page's daily one: drawn again
  function onRemoteCells(names) {
    let n = 0;
    // cells from the server: the sources are read again (only sheets that just show pivots don't count)
    const hosts = new Set(pivots().map(p => p.sheet));
    for (const p of pivots()) if (p.source) hosts.delete(p.source.sheet);
    if (names.some(name => !hosts.has(name))) dropSourceCache();
    // a source the server keeps (liveSource, e.g. "Datos TD" of Plan de cosecha) changed: the table is drawn again
    let shared = 0;
    for (const p of pivots()) {
      if (!p.liveSource || !names.includes(p.source.sheet) || !wb().sheets[p.sheet] || !wb().sheets[p.source.sheet]) continue;
      try { renderPivot(p); App().markDirty(p.sheet); shared++; n++; } catch (err) { console.error('Tabla dinámica', p.name, err); }
    }
    if (shared) setTimeout(() => App().save(), 0);
    for (const p of pivots()) {
      if (p.liveSource && names.includes(p.source.sheet)) continue;
      if (!localView[p.id] || !names.includes(p.sheet) || !wb().sheets[p.sheet]) continue;
      try { renderPivot(p); n++; } catch (err) { console.error('Tabla dinámica', p.name, err); }
    }
    return n;
  }

  // write a pivot into its sheet (cut: Corte Diario); returns the area written
  function writePivot(p, cut) {
    const sheet = wb().sheets[p.sheet];
    if (!sheet) return;
    const { grid, tableTop } = computeGrid(p, cut);
    const anchor = p.anchor ? parseCoord(p.anchor) : null;
    const loc = parseRange(p.location);
    const top = anchor ? anchor.row : loc.r1 - ((p.filters || []).length ? (p.filters.length + 1) : 0);
    const left = anchor ? anchor.col : loc.c1;
    // clear the previous output. p.area lives in the book's pivot list, which another open page can
    // overwrite with an older copy: the sheet also remembers what was written (sheet.pivotAreas, saved
    // with its cells) and the larger of both is cleared, so no rows / columns of an older layout remain
    const old = p.area ? parseRange(p.area) : null;
    const written = sheet.pivotAreas && sheet.pivotAreas[p.id] ? parseRange(sheet.pivotAreas[p.id]) : null;
    let clearArea = old || { r1: Math.max(1, top), r2: loc ? loc.r2 : top, c1: left, c2: loc ? loc.c2 : left };
    if (written) {
      clearArea = {
        r1: Math.min(clearArea.r1, written.r1), r2: Math.max(clearArea.r2, written.r2),
        c1: Math.min(clearArea.c1, written.c1), c2: Math.max(clearArea.c2, written.c2)
      };
    }
    const gapRow = (p.filters || []).length ? top + p.filters.length : null; // not part of the pivot: user text there stays
    for (let r = clearArea.r1; r <= clearArea.r2; r++) {
      // The spacer row belongs to the pivot's generated layout. Clear it too
      // so a removed page filter can never remain visible above the table.
      for (let c = clearArea.c1; c <= clearArea.c2; c++) delete sheet.cells[`${indexToCol(c)}${r}`];
    }
    // every cell a pivot writes carries its id (pv). When two computers draw it at the same time with a
    // different size, the last save can keep the smaller area and the other one's extra rows stayed below the
    // table forever (an old "Total general" under the table): they still carry the id, so they go away here
    for (const coord of Object.keys(sheet.cells)) {
      const old = sheet.cells[coord];
      if (old && old.pv === p.id) delete sheet.cells[coord];
    }
    let maxC = 0;
    p.toggles = {};
    // the last output written is the one on screen (shared, then this computer's own view)
    const panelCells = {};
    if (PANEL_PIVOTS.has(p.id)) panelState[p.id] = { cells: panelCells, view: p, cut, sheet: p.sheet };
    const minCells = {};
    if (REUNION_PIVOTS.has(p.id)) minState[p.id] = { cells: minCells, sheet: p.sheet, source: p.source.sheet };
    grid.forEach((row, i) => {
      if (!row) return;
      row.forEach((cell, j) => {
        if (!cell) return;
        maxC = Math.max(maxC, j);
        const coord = `${indexToCol(left + j)}${top + i}`;
        if (cell.toggle) p.toggles[coord] = cell.toggle;
        if (cell.info) panelCells[coord] = cell.info;
        if (cell.minEdit) minCells[coord] = cell.minEdit;
        const entry = {};
        if (cell.v !== null && cell.v !== undefined && cell.v !== '') entry.v = cell.v;
        if (cell.s && Object.keys(cell.s).length) entry.s = JSON.parse(JSON.stringify(cell.s));
        // negatives: the whole cell in red (Excel's light red fill with dark red text)
        // (orange when the remanente of the previous week covers it, see CARRY_PIVOTS)
        if (typeof cell.v === 'number' && cell.v < 0) entry.s = { ...(entry.s || {}), ...(cell.orange ? ORANGE : { bg: '#ffc7ce', color: '#9c0006' }) };
        else if (cell.green && typeof cell.v === 'number' && cell.v > 0) entry.s = { ...(entry.s || {}), bg: '#c6efce', color: '#006100' };
        if (Object.keys(entry).length) { entry.pv = p.id; sheet.cells[coord] = entry; }
      });
    });
    const bottom = top + Math.max(grid.length, 1) - 1;
    p.anchor = `${indexToCol(left)}${Math.max(1, top)}`;
    p.location = `${indexToCol(left)}${top + tableTop}:${indexToCol(left + maxC)}${bottom}`;
    p.area = `${indexToCol(left)}${Math.max(1, top)}:${indexToCol(left + maxC)}${bottom}`;
    sheet.pivotAreas = { ...(sheet.pivotAreas || {}), [p.id]: p.area };
    sheet.maxRow = Math.max(sheet.maxRow || 100, bottom + 20);
    sheet.maxCol = Math.max(sheet.maxCol || 20, left + maxC + 3);
    const widths = sheet.colWidths = sheet.colWidths || {};
    const firstCol = indexToCol(left);
    if (!widths[firstCol]) widths[firstCol] = 22;
  }

  function areaOf(p) {
    p = viewOf(p);
    if (p.area) return parseRange(p.area);
    const loc = parseRange(p.location);
    if (!loc) return null;
    const extra = (p.filters || []).length ? p.filters.length + 1 : 0;
    return { ...loc, r1: Math.max(1, loc.r1 - extra) };
  }

  function pivotAt(sheetName, coord) {
    const pt = parseCoord(coord);
    if (!pt) return null;
    return pivots().find(p => {
      if (p.sheet !== sheetName) return false;
      const a = areaOf(p);
      return a && pt.row >= a.r1 && pt.row <= a.r2 && pt.col >= a.c1 && pt.col <= a.c2;
    }) || null;
  }

  function commit(p, message) {
    const snap = snapCells([p.sheet]);
    try {
      renderPivot(p);
    } catch (e) {
      App().toast(e.message, true);
      return;
    }
    App().markDirty(p.sheet);
    recalcOwn(snap);
    App().save();
    if (message) App().toast(message);
  }

  // ---------------------------------------------------------------- create dialog
  function currentRegion(sheetName, coord) {
    const sheet = wb().sheets[sheetName];
    const filled = (r, c) => {
      const cell = sheet.cells[`${indexToCol(c)}${r}`];
      return !!(cell && ((cell.v !== undefined && cell.v !== null && cell.v !== '') || cell.f));
    };
    const p = parseCoord(coord);
    let g = { r1: p.row, r2: p.row, c1: p.col, c2: p.col };
    let grew = true;
    while (grew) {
      grew = false;
      const rowHas = r => { for (let c = Math.max(1, g.c1 - 1); c <= g.c2 + 1; c++) if (filled(r, c)) return true; return false; };
      const colHas = c => { for (let r = Math.max(1, g.r1 - 1); r <= g.r2 + 1; r++) if (filled(r, c)) return true; return false; };
      if (g.r1 > 1 && rowHas(g.r1 - 1)) { g.r1--; grew = true; }
      if (rowHas(g.r2 + 1)) { g.r2++; grew = true; }
      if (g.c1 > 1 && colHas(g.c1 - 1)) { g.c1--; grew = true; }
      if (colHas(g.c2 + 1)) { g.c2++; grew = true; }
      if (g.r2 - g.r1 > 200000) break;
    }
    return g;
  }

  function uniqueSheetName() {
    let i = 1;
    while (wb().sheets[`Hoja${i}`]) i++;
    return `Hoja${i}`;
  }

  function uniquePivotName() {
    let i = 1;
    const names = new Set(pivots().map(p => p.name));
    while (names.has(`TablaDinámica${i}`)) i++;
    return `TablaDinámica${i}`;
  }

  function openCreateDialog() {
    const sheetName = App().getActiveSheet();
    const sel = App().getSelectionBounds();
    let g = sel.isMulti ? sel : currentRegion(sheetName, `${indexToCol(sel.minCol)}${sel.minRow}`);
    if (sel.isMulti) g = { r1: sel.minRow, r2: sel.maxRow, c1: sel.minCol, c2: sel.maxCol };
    const needsQuote = !/^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheetName);
    const srcText = `${needsQuote ? `'${sheetName.replace(/'/g, "''")}'` : sheetName}!${rangeStr(g)}`;

    const wrap = document.createElement('div');
    wrap.className = 'pv-overlay no-print';
    wrap.innerHTML = `
      <div class="pv-dialog" role="dialog" aria-modal="true">
        <div class="pv-dialog-title">Crear tabla dinámica</div>
        <div class="pv-dialog-body">
          <label class="pv-label">Seleccione una tabla o rango</label>
          <input class="pv-input" id="pvSource" value="${escapeHtml(srcText)}" />
          <label class="pv-label">Elija dónde desea colocar el informe de tabla dinámica</label>
          <label class="pv-radio"><input type="radio" name="pvDest" value="new" checked /> Nueva hoja de cálculo</label>
          <label class="pv-radio"><input type="radio" name="pvDest" value="existing" /> Hoja de cálculo existente</label>
          <input class="pv-input" id="pvDestRef" placeholder="Ubicación, p. ej. Hoja1!A3" disabled />
          <div class="pv-error" id="pvError"></div>
        </div>
        <div class="pv-dialog-actions">
          <button type="button" class="pv-btn primary" data-act="ok">Aceptar</button>
          <button type="button" class="pv-btn" data-act="cancel">Cancelar</button>
        </div>
      </div>`;
    document.body.appendChild(wrap);
    document.body.classList.add('modal-open');
    const close = () => { wrap.remove(); document.body.classList.remove('modal-open'); };
    const destRef = wrap.querySelector('#pvDestRef');
    wrap.querySelectorAll('input[name="pvDest"]').forEach(r => r.addEventListener('change', () => {
      destRef.disabled = wrap.querySelector('input[name="pvDest"]:checked').value !== 'existing';
      if (!destRef.disabled) destRef.focus();
    }));
    wrap.addEventListener('keydown', e => { if (e.key === 'Escape') close(); });
    wrap.addEventListener('click', e => {
      const act = e.target.closest('[data-act]')?.dataset.act;
      if (act === 'cancel') return close();
      if (act !== 'ok') return;
      const err = wrap.querySelector('#pvError');
      const src = parseSheetRef(wrap.querySelector('#pvSource').value, sheetName);
      if (!src || !parseRange(src.ref) || !wb().sheets[src.sheet]) { err.textContent = 'La referencia del origen no es válida.'; return; }
      const sg = parseRange(src.ref);
      if (sg.r2 - sg.r1 < 1) { err.textContent = 'El rango debe tener encabezados y al menos una fila de datos.'; return; }
      let target;
      if (wrap.querySelector('input[name="pvDest"]:checked').value === 'new') {
        const name = uniqueSheetName();
        App().pushUndo([name]);
        const w = wb();
        w.sheets[name] = { maxRow: 100, maxCol: 20, colWidths: {}, merges: [], cells: {} };
        const idx = w.sheetOrder.indexOf(sheetName);
        w.sheetOrder.splice(idx >= 0 ? idx : w.sheetOrder.length, 0, name);
        target = { sheet: name, anchor: 'A3' };
      } else {
        const t = parseSheetRef(destRef.value, sheetName);
        if (!t || !parseCoord(t.ref.split(':')[0]) || !wb().sheets[t.sheet]) { err.textContent = 'La ubicación de destino no es válida.'; return; }
        App().pushUndo([t.sheet]);
        target = { sheet: t.sheet, anchor: parseCoord(t.ref.split(':')[0]).coord };
      }
      const p = {
        id: `pv${Date.now()}`, name: uniquePivotName(), sheet: target.sheet, anchor: target.anchor,
        location: `${target.anchor}:${target.anchor}`, source: src,
        rows: [], cols: [], values: [], filters: [], hidden: {}, grandRows: true, grandCols: true
      };
      pivots().push(p);
      close();
      renderPivot(p);
      App().markDirty(p.sheet);
      recalcOwn();
      if (App().getActiveSheet() !== p.sheet) App().switchSheet(p.sheet);
      App().selectCoord(p.anchor);
      App().save();
      openPanel(p);
    });
    setTimeout(() => wrap.querySelector('#pvSource').select(), 0);
  }

  function parseSheetRef(text, defaultSheet) {
    const s = String(text || '').trim().replace(/^=/, '');
    const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(s);
    if (m) return { sheet: (m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]).trim(), ref: m[3].replace(/\$/g, '').trim().toUpperCase() };
    return { sheet: defaultSheet, ref: s.replace(/\$/g, '').toUpperCase() };
  }

  // ---------------------------------------------------------------- field list panel
  let panel = null;
  let panelPivotId = null;

  // the panel can be shrunk to a thin strip (›); the choice is remembered in this browser, so moving
  // around a pivot or changing sheets doesn't open it again until the strip is clicked
  const MIN_KEY = 'reunion123_pivot_panel_min';
  const isMinimized = () => { try { return localStorage.getItem(MIN_KEY) === '1'; } catch (e) { return false; } };
  function applyMinimized(min) {
    if (panel) panel.classList.toggle('pv-min', min);
    document.body.classList.toggle('pv-panel-min', !!panel && min);
  }
  function setMinimized(min) {
    try { if (min) localStorage.setItem(MIN_KEY, '1'); else localStorage.removeItem(MIN_KEY); } catch (e) { /* not remembered */ }
    applyMinimized(min);
    App().render(); // the grid gets / gives back the width
  }

  function closePanel() {
    if (panel) panel.remove();
    panel = null;
    panelPivotId = null;
    document.body.classList.remove('pv-panel-open', 'pv-panel-min');
  }

  function openPanel(p) {
    let fields;
    try { fields = readSource(p).fields; } catch (e) { App().toast(e.message, true); return; }
    if (!panel) {
      panel = document.createElement('aside');
      panel.className = 'pv-panel no-print';
      document.body.appendChild(panel);
      document.body.classList.add('pv-panel-open');
      panel.addEventListener('click', e => {
        if (e.target.closest('[data-minimize]')) setMinimized(true);
        else if (e.target.closest('[data-expand]')) setMinimized(false);
      });
    }
    panelPivotId = p.id;
    const lay = mineOf(p); // the field layout this computer sees (its own on LAYOUT_PERSONAL pivots)
    const used = new Set([...lay.rows, ...lay.cols, ...lay.values.map(v => v.field), ...lay.filters.map(f => f.field)]);
    const chip = (zone, field, label, extra = '') => `
      <div class="pv-chip" draggable="true" data-zone="${zone}" data-field="${escapeHtml(field)}">
        <span>${escapeHtml(label)}</span>
        <span class="pv-chip-actions">${extra}<button type="button" class="pv-x" data-remove title="Quitar">✕</button></span>
      </div>`;
    const zoneHtml = (zone, title, items) => `
      <div class="pv-zone" data-zone="${zone}">
        <div class="pv-zone-title">${title}</div>
        <div class="pv-zone-body">${items || '<div class="pv-zone-empty">Arrastrá campos aquí</div>'}</div>
      </div>`;
    const aggSelect = v => `<select class="pv-agg" data-field="${escapeHtml(v.field)}" title="Resumir valores por">${Object.entries(AGG_LABEL).map(([k, l]) => `<option value="${k}"${k === v.agg ? ' selected' : ''}>${l}</option>`).join('')}</select>`;
    const mv = mineOf(p); // this computer's filters
    const filterBtn = (zone, f) => `<button type="button" class="pv-filter-btn${((mv.hidden || {})[f] || []).length || (zone === 'filters' && (mv.filters.find(x => x.field === f) || {}).selected) ? ' active' : ''}" data-filter="${escapeHtml(f)}" title="Filtrar">⏷</button>`;

    panel.innerHTML = `
      <button type="button" class="pv-strip" data-expand title="Mostrar campos de la tabla dinámica"><span>‹ Campos</span></button>
      <header class="pv-panel-head">
        <div>
          <div class="pv-panel-title">Campos de tabla dinámica</div>
          <div class="pv-panel-sub">${escapeHtml(p.name)} · origen ${escapeHtml(p.source.sheet)}!${escapeHtml(p.source.ref)}</div>
        </div>
        <div class="pv-head-btns">
          <button type="button" class="pv-close" data-minimize title="Minimizar">›</button>
          <button type="button" class="pv-close" data-close title="Cerrar">✕</button>
        </div>
      </header>
      <input type="search" class="pv-search" placeholder="Buscar campo" />
      <div class="pv-fields">
        ${fields.map(f => `<label class="pv-field" draggable="true" data-field="${escapeHtml(f)}"><input type="checkbox" ${used.has(f) ? 'checked' : ''} data-toggle="${escapeHtml(f)}" /> ${escapeHtml(f)}</label>`).join('')}
      </div>
      <div class="pv-zones">
        ${zoneHtml('filters', 'Filtros', lay.filters.map(f => chip('filters', f.field, f.field, filterBtn('filters', f.field))).join(''))}
        ${zoneHtml('cols', 'Columnas', lay.cols.map(f => chip('cols', f, f === VALUES ? `Σ ${T.values}` : f, f === VALUES ? '' : filterBtn('cols', f))).join(''))}
        ${zoneHtml('rows', 'Filas', lay.rows.map(f => chip('rows', f, f === VALUES ? `Σ ${T.values}` : f, f === VALUES ? '' : filterBtn('rows', f))).join(''))}
        ${zoneHtml('values', 'Valores', lay.values.map(v => chip('values', v.field, v.name, aggSelect(v))).join(''))}
      </div>
      <footer class="pv-panel-foot">
        <button type="button" class="pv-btn" data-delete>Eliminar tabla</button>
        <button type="button" class="pv-btn primary" data-refresh>Actualizar</button>
      </footer>`;
    bindPanel(p, fields);
    applyMinimized(isMinimized());
  }

  function currentPivot() { return pivots().find(x => x.id === panelPivotId); }

  function ensureValuesPseudoField(p) {
    const inCols = p.cols.includes(VALUES), inRows = p.rows.includes(VALUES);
    if (p.values.length > 1 && !inCols && !inRows) p.cols.push(VALUES);
    if (p.values.length <= 1) { p.cols = p.cols.filter(f => f !== VALUES); p.rows = p.rows.filter(f => f !== VALUES); }
  }

  function removeField(p, zone, field) {
    if (zone === 'rows') p.rows = p.rows.filter(f => f !== field);
    if (zone === 'cols') p.cols = p.cols.filter(f => f !== field);
    if (zone === 'filters') p.filters = p.filters.filter(f => f.field !== field);
    if (zone === 'values') {
      const i = p.values.findIndex(v => v.field === field);
      if (i >= 0) p.values.splice(i, 1);
    }
    ensureValuesPseudoField(p);
  }

  // put `field` at position `index` of a zone (rows, cols, filters or values)
  function moveInZone(p, zone, field, index) {
    const list = zone === 'filters' ? p.filters : zone === 'values' ? p.values : p[zone];
    const keyOf = x => (zone === 'filters' || zone === 'values' ? x.field : x);
    const from = zone === 'values' ? list.map(keyOf).lastIndexOf(field) : list.findIndex(x => keyOf(x) === field);
    if (from < 0) return;
    const [item] = list.splice(from, 1);
    list.splice(Math.max(0, Math.min(index, list.length)), 0, item);
  }

  function addField(p, zone, field, isNumeric) {
    if (field === VALUES) {
      p.rows = p.rows.filter(f => f !== VALUES); p.cols = p.cols.filter(f => f !== VALUES);
      (zone === 'rows' ? p.rows : p.cols).push(VALUES);
      return;
    }
    // a field lives in only one of rows/cols/filters (values may repeat it)
    if (zone !== 'values') {
      p.rows = p.rows.filter(f => f !== field);
      p.cols = p.cols.filter(f => f !== field);
      p.filters = p.filters.filter(f => f.field !== field);
    }
    if (zone === 'rows') p.rows.push(field);
    else if (zone === 'cols') p.cols.splice(p.cols.includes(VALUES) ? p.cols.indexOf(VALUES) : p.cols.length, 0, field);
    else if (zone === 'filters') p.filters.push({ field, selected: null });
    else if (zone === 'values') {
      const agg = isNumeric ? 'sum' : 'count';
      p.values.push({ field, agg, name: `${AGG_LABEL[agg]} de ${field}` });
    }
    ensureValuesPseudoField(p);
  }

  function isNumericField(p, field) {
    try {
      const { records } = readSource(p);
      let nums = 0, vals = 0;
      for (const r of records.slice(0, 500)) { const v = r[field]; if (v === null) continue; vals++; if (typeof v === 'number') nums++; }
      return vals > 0 && nums / vals >= 0.6;
    } catch (e) { return false; }
  }

  function change(fn) {
    const p = currentPivot();
    if (!p) return;
    if (LAYOUT_PERSONAL.has(p.id)) {
      // only this computer: the change works on a copy of its layout; the book's pivot is not touched
      const v = mineOf(p);
      const w = { ...p, rows: [...v.rows], cols: [...v.cols], values: JSON.parse(JSON.stringify(v.values)), filters: JSON.parse(JSON.stringify(v.filters)) };
      fn(w);
      changePersonal(p, pw => { pw.fieldLayout = { rows: w.rows, cols: w.cols, values: w.values, filters: w.filters.map(f => f.field) }; });
      redrawMine(p);
      openPanel(p);
      return;
    }
    App().pushUndo([p.sheet]);
    fn(p);
    commit(p);
    openPanel(p);
  }

  function bindPanel(p, fields) {
    panel.querySelector('[data-close]').addEventListener('click', closePanel);
    panel.querySelector('.pv-search').addEventListener('input', e => {
      const q = e.target.value.trim().toLowerCase();
      panel.querySelectorAll('.pv-field').forEach(el => { el.style.display = !q || el.dataset.field.toLowerCase().includes(q) ? '' : 'none'; });
    });
    panel.querySelectorAll('[data-toggle]').forEach(cb => cb.addEventListener('change', () => {
      const field = cb.dataset.toggle;
      change(pv => {
        if (cb.checked) {
          const numeric = isNumericField(pv, field);
          addField(pv, numeric ? 'values' : 'rows', field, numeric);
        } else {
          ['rows', 'cols', 'filters', 'values'].forEach(z => removeField(pv, z, field));
          while (pv.values.some(v => v.field === field)) removeField(pv, 'values', field);
        }
      });
    }));
    panel.querySelectorAll('[data-remove]').forEach(btn => btn.addEventListener('click', () => {
      const chipEl = btn.closest('.pv-chip');
      change(pv => removeField(pv, chipEl.dataset.zone, chipEl.dataset.field));
    }));
    panel.querySelectorAll('.pv-agg').forEach(sel => sel.addEventListener('change', () => {
      const field = sel.dataset.field;
      change(pv => {
        const v = pv.values.find(x => x.field === field);
        if (v) { v.agg = sel.value; v.name = `${AGG_LABEL[sel.value]} de ${field}`; }
      });
    }));
    panel.querySelectorAll('[data-filter]').forEach(btn => btn.addEventListener('click', e => {
      e.stopPropagation();
      const chip = btn.closest('.pv-chip');
      const zone = chip.dataset.zone;
      // Use the same field menu as the buttons rendered inside the pivot so
      // page filters, row labels and column labels share one apply/clear path.
      openFieldMenu(btn, p, zone, zone === 'filters' ? btn.dataset.filter : null);
    }));
    panel.querySelector('[data-refresh]').addEventListener('click', () => {
      const pv = currentPivot();
      if (!pv) return;
      App().pushUndo([pv.sheet]);
      commit(pv, 'Tabla dinámica actualizada');
      openPanel(pv);
    });
    panel.querySelector('[data-delete]').addEventListener('click', () => {
      const pv = currentPivot();
      if (!pv || !confirm(`¿Eliminar la tabla dinámica "${pv.name}"?`)) return;
      App().pushUndo([pv.sheet]);
      const sheet = wb().sheets[pv.sheet];
      const written = sheet && sheet.pivotAreas && sheet.pivotAreas[pv.id];
      for (const a of [areaOf(pv), written ? parseRange(written) : null]) {
        if (a && sheet) for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) delete sheet.cells[`${indexToCol(c)}${r}`];
      }
      if (written) { sheet.pivotAreas = { ...sheet.pivotAreas }; delete sheet.pivotAreas[pv.id]; }
      wb().pivots = pivots().filter(x => x.id !== pv.id);
      App().markDirty(pv.sheet);
      recalcOwn();
      App().save();
      closePanel();
    });

    // drag & drop between the field list and the four zones
    let drag = null;
    panel.addEventListener('dragstart', e => {
      const el = e.target.closest('[draggable="true"]');
      if (!el) return;
      drag = { field: el.dataset.field, from: el.dataset.zone || null };
      e.dataTransfer.setData('text/plain', drag.field);
      e.dataTransfer.effectAllowed = 'move';
    });
    // position inside a zone where the field would land (chips above the pointer come first)
    const dropIndex = (zoneEl, y) => {
      const chips = [...zoneEl.querySelectorAll('.pv-chip')].filter(c => !(drag && c.dataset.zone === drag.from && c.dataset.field === drag.field));
      let i = 0;
      for (const c of chips) { const r = c.getBoundingClientRect(); if (y > r.top + r.height / 2) i++; }
      return { index: i, chips };
    };
    const clearMarks = () => panel.querySelectorAll('.pv-chip.drop-before, .pv-chip.drop-after').forEach(c => c.classList.remove('drop-before', 'drop-after'));
    panel.querySelectorAll('.pv-zone').forEach(zoneEl => {
      zoneEl.addEventListener('dragover', e => {
        e.preventDefault();
        zoneEl.classList.add('over');
        clearMarks();
        const { index, chips } = dropIndex(zoneEl, e.clientY);
        if (chips.length) (index < chips.length ? chips[index] : chips[chips.length - 1]).classList.add(index < chips.length ? 'drop-before' : 'drop-after');
      });
      zoneEl.addEventListener('dragleave', e => { if (!zoneEl.contains(e.relatedTarget)) { zoneEl.classList.remove('over'); clearMarks(); } });
      zoneEl.addEventListener('drop', e => {
        e.preventDefault();
        zoneEl.classList.remove('over');
        clearMarks();
        if (!drag) return;
        const to = zoneEl.dataset.zone;
        const { field, from } = drag;
        const { index } = dropIndex(zoneEl, e.clientY);
        drag = null;
        change(pv => {
          if (from === to) { moveInZone(pv, to, field, index); return; } // reorder inside the zone
          if (from) removeField(pv, from, field);
          if (field === VALUES && to !== 'rows' && to !== 'cols') return;
          addField(pv, to, field, to === 'values' ? isNumericField(pv, field) : false);
          moveInZone(pv, to, field, index);
        });
      });
    });
    panel.addEventListener('dragend', () => { drag = null; });
  }

  // checklist of items for a row/column/filter field
  let itemMenu = null;
  function closeItemFilter() { if (itemMenu) { itemMenu.remove(); itemMenu = null; } }
  function openItemFilter(anchor, field, zone) {
    closeItemFilter();
    const p = currentPivot();
    if (!p) return;
    let records;
    try { records = readSource(p).records; } catch (e) { return; }
    const map = new Map();
    for (const r of records) { const k = itemKey(r[field]); if (!map.has(k)) map.set(k, r[field]); }
    const items = [...map.values()].sort(compareItems);
    const view = mineOf(p); // this computer's filters
    const hidden = new Set(((view.hidden || {})[field] || []).map(itemKey));
    const filterDef = zone === 'filters' ? view.filters.find(f => f.field === field) : null;
    const selected = filterDef && filterDef.selected ? new Set(filterDef.selected.map(itemKey)) : null;
    const isOn = v => !hidden.has(itemKey(v)) && (!selected || selected.has(itemKey(v)));
    itemMenu = document.createElement('div');
    itemMenu.className = 'af-menu pv-item-menu no-print';
    itemMenu.innerHTML = `
      <div class="pv-item-title">${escapeHtml(field)}</div>
      <input type="search" class="af-search" placeholder="Buscar" />
      <div class="af-list">
        <label class="af-item af-all"><input type="checkbox" data-all /> (Seleccionar todo)</label>
        ${items.map((v, i) => `<label class="af-item" data-text="${escapeHtml(String(itemLabel(v)).toLowerCase())}"><input type="checkbox" data-i="${i}" ${isOn(v) ? 'checked' : ''} /> ${escapeHtml(itemLabel(v))}</label>`).join('')}
      </div>
      <div class="af-footer">
        <button type="button" class="af-ok" data-ok>Aceptar</button>
        <button type="button" class="af-cancel" data-cancel>Cancelar</button>
      </div>`;
    document.body.appendChild(itemMenu);
    const rect = anchor.getBoundingClientRect();
    itemMenu.style.left = `${Math.max(8, Math.min(window.innerWidth - 270, rect.left - 230))}px`;
    itemMenu.style.top = `${Math.max(8, Math.min(window.innerHeight - 420, rect.bottom + 4))}px`;
    const boxes = () => [...itemMenu.querySelectorAll('[data-i]')];
    const all = itemMenu.querySelector('[data-all]');
    const sync = () => { all.checked = boxes().every(b => b.checked); all.indeterminate = !all.checked && boxes().some(b => b.checked); };
    sync();
    all.addEventListener('change', () => { boxes().forEach(b => { if (b.closest('.af-item').style.display !== 'none') b.checked = all.checked; }); sync(); });
    itemMenu.querySelector('.af-list').addEventListener('change', e => { if (!e.target.matches('[data-all]')) sync(); });
    itemMenu.querySelector('.af-search').addEventListener('input', e => {
      const q = e.target.value.trim().toLowerCase();
      itemMenu.querySelectorAll('.af-item:not(.af-all)').forEach(el => { el.style.display = !q || el.dataset.text.includes(q) ? '' : 'none'; });
    });
    itemMenu.querySelector('[data-cancel]').addEventListener('click', closeItemFilter);
    itemMenu.querySelector('[data-ok]').addEventListener('click', () => {
      const on = boxes().filter(b => b.checked).map(b => items[Number(b.dataset.i)]);
      const off = boxes().filter(b => !b.checked).map(b => items[Number(b.dataset.i)]);
      closeItemFilter();
      changePersonal(p, pv => {
        pv.hidden = pv.hidden || {};
        if (zone === 'filters') {
          let f = pv.filters.find(x => x.field === field);
          if (!f) pv.filters.push(f = { field, selected: null });
          delete pv.hidden[field];
          f.selected = off.length ? on : null;
        } else if (off.length) pv.hidden[field] = off;
        else delete pv.hidden[field];
      });
      redrawMine(p);
      openPanel(p);
    });
  }

  document.addEventListener('mousedown', e => {
    if (itemMenu && !itemMenu.contains(e.target) && !e.target.closest('[data-filter]')) closeItemFilter();
  });

  // ---------------------------------------------------------------- hooks
  function onSelectionChange(sheetName, coord) {
    const p = pivotAt(sheetName, coord);
    if (p) { if (panelPivotId !== p.id) openPanel(p); }
    else if (panel) closePanel();
  }

  function onSheetRenamed(oldName, newName) {
    for (const p of pivots()) {
      if (p.sheet === oldName) p.sheet = newName;
      if (p.source && p.source.sheet === oldName) p.source.sheet = newName;
    }
  }

  function onSheetDeleted(name) {
    wb().pivots = pivots().filter(p => p.sheet !== name);
    if (panel && !currentPivot()) closePanel();
  }

  document.getElementById('btnInsertPivot')?.addEventListener('click', openCreateDialog);
  document.getElementById('btnRefreshPivots')?.addEventListener('click', () => {
    const sheetName = App().getActiveSheet();
    const list = pivots().filter(p => p.sheet === sheetName);
    if (!list.length) return App().toast('Esta hoja no tiene tablas dinámicas', true);
    dropSourceCache(); // "Actualizar" always reads the source again
    App().pushUndo([sheetName]);
    const snap = snapCells([sheetName]);
    let ok = 0;
    for (const p of list) { try { renderPivot(p); ok++; } catch (e) { App().toast(e.message, true); } }
    App().markDirty(sheetName);
    recalcOwn(snap);
    App().save();
    App().toast(`${ok} tabla(s) dinámica(s) actualizada(s)`);
    const pv = currentPivot();
    if (pv) openPanel(pv);
  });

  // +/- inside the pivot cells that can expand or collapse (drawn by app.js through cellExtra)
  function cellExtra(sheetName, r, c) {
    const list = (wb() && wb().pivots) || [];
    if (!list.length) return '';
    const coord = `${indexToCol(c)}${r}`;
    for (const p0 of list) {
      if (p0.sheet !== sheetName) continue;
      const p = viewOf(p0);
      if (coord === corteCoord(p)) {
        const mode = corteOf(p);
        return `<span class="pv-corte">`
          + `<button type="button" class="pv-corte-btn${mode === 'diario' ? ' active' : ''}" data-pv="${escapeHtml(p.id)}" data-mode="diario" title="Semana actual: solo de hoy al viernes">Corte Diario</button>`
          + `<button type="button" class="pv-corte-btn${mode === 'semanal' ? ' active' : ''}" data-pv="${escapeHtml(p.id)}" data-mode="semanal" title="Semana actual completa (sábado a viernes)">Corte Semanal</button>`
          + `</span>`;
      }
      if (p.toggles) {
        const t = p.toggles[coord];
      if (t && t.kind === 'filter') {
        const fieldsOf = t.axis === 'rows' ? p.rows : t.axis === 'cols' ? p.cols : [t.field];
        const active = fieldsOf.some(f => ((p.hidden || {})[f] || []).length) || (t.axis === 'filters' && (p.filters.find(x => x.field === t.field) || {}).selected);
        return `<button type="button" class="pv-filter-cell${active ? ' active' : ''}" data-pv="${escapeHtml(p.id)}" data-coord="${coord}" title="Filtrar y ordenar">${active ? '⏷' : '▾'}</button>`;
      }
      if (t) return `<button type="button" class="pv-toggle" data-pv="${escapeHtml(p.id)}" data-coord="${coord}" title="${t.open ? 'Contraer' : 'Expandir'}">${t.open ? '−' : '+'}</button>`;
      }
      const anchor = p.anchor ? parseCoord(p.anchor) : null;
      const loc = p.location ? parseRange(p.location) : null;
      if (!p.filters?.length || (!anchor && !loc)) continue;
      const top = anchor ? anchor.row : loc.r1 - p.filters.length - 1;
      const left = anchor ? anchor.col : loc.c1;
      for (let i = 0; i < p.filters.length; i += 1) {
        if (coord === `${indexToCol(left + 1)}${top + i}`) {
          return `<button type="button" class="pv-page-filter" data-pv="${escapeHtml(p.id)}" data-coord="${coord}" title="Abrir filtro de ${escapeHtml(p.filters[i].field)}">▾</button>`;
        }
      }
    }
    return '';
  }
  // where the Corte buttons go: the empty row between the page filters and the table (else above it)
  function corteCoord(p) {
    const anchor = p.anchor ? parseCoord(p.anchor) : null;
    const loc = p.location ? parseRange(p.location) : null;
    if (!anchor && !loc) return null;
    const nf = (p.filters || []).length;
    const top = anchor ? anchor.row : loc.r1 - (nf ? nf + 1 : 0);
    const left = anchor ? anchor.col : loc.c1;
    const row = nf ? top + nf : top - 1;
    return row >= 1 ? `${indexToCol(left)}${row}` : null;
  }
  function toggleItem(p, t) {
    const listKey = (p.collapseAll && p.collapseAll[t.field]) ? 'expanded' : 'collapsed';
    const store = p[listKey] = p[listKey] || {};
    const list = store[t.field] = store[t.field] || [];
    const i = list.findIndex(v => itemKey(v) === itemKey(t.value));
    if (i >= 0) list.splice(i, 1); else list.push(t.value);
  }
  document.addEventListener('mousedown', e => {
    const cbtn = e.target.closest && e.target.closest('.pv-corte-btn');
    if (cbtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      const p = pivots().find(x => x.id === cbtn.dataset.pv);
      if (!p || corteOf(p) === cbtn.dataset.mode) return;
      setCorte(p, cbtn.dataset.mode);
      const vp = document.getElementById('spreadsheetViewport');
      const { scrollTop, scrollLeft } = vp;
      const snap = snapCells([p.sheet]);
      try { renderPivot(p); } catch (err) { App().toast(err.message, true); }
      recalcOwn(snap); // only this page: nothing is saved
      vp.scrollTop = scrollTop;
      vp.scrollLeft = scrollLeft;
      return;
    }
    const fbtn = e.target.closest && e.target.closest('.pv-filter-cell, .pv-page-filter');
    if (fbtn) {
      e.preventDefault();
      e.stopImmediatePropagation(); // no other handler may open a second menu
      const p0 = pivots().find(x => x.id === fbtn.dataset.pv);
      if (!p0) return;
      const p = viewOf(p0);
      const t = p.toggles && p.toggles[fbtn.dataset.coord];
      if (t && t.kind === 'filter') { openFieldMenu(fbtn, p0, t.axis, t.axis === 'filters' ? t.field : null); return; }
      // page filter button: the field is the one written in the cell to its left
      const pc = parseCoord(fbtn.dataset.coord);
      const label = pc && ((wb().sheets[p.sheet].cells[`${indexToCol(pc.col - 1)}${pc.row}`] || {}).v);
      const pf = mineOf(p0).filters; // this computer's filter fields (LAYOUT_PERSONAL)
      const f = pf.find(x => x.field === label) || pf[0];
      if (f) openFieldMenu(fbtn, p0, 'filters', f.field);
      return;
    }
    // Make the complete pivot header cell clickable as well as its small
    // arrow. This matches Excel's behavior and avoids missed clicks on the
    // text "Etiquetas de fila", "Etiquetas de columna" or the filter label.
    const cell = e.target.closest && e.target.closest('.excel-grid td[data-coord]');
    if (cell) {
      const sheetName = App().getActiveSheet();
      const p = pivots().find(x => x.sheet === sheetName);
      const t = p && viewOf(p).toggles && viewOf(p).toggles[cell.dataset.coord];
      if (t && t.kind === 'filter') {
        e.preventDefault();
        e.stopImmediatePropagation();
        openFieldMenu(cell, p, t.axis, t.axis === 'filters' ? t.field : null);
        return;
      }
    }
    const btn = e.target.closest && e.target.closest('.pv-toggle');
    if (!btn) return;
    e.preventDefault();
    e.stopPropagation();
    const p = pivots().find(x => x.id === btn.dataset.pv);
    const t = p && viewOf(p).toggles && viewOf(p).toggles[btn.dataset.coord];
    if (!t) return;
    changePersonal(p, w => {
      w.collapseAll = p.collapseAll;
      toggleItem(w, t);
      delete w.collapseAll;
    });
    redrawMine(p);
  }, true);

  // Excel-style page filters: clicking the filter value itself (for example,
  // "(Todas)" in the Distribuidor row) opens the checklist.
  document.addEventListener('mousedown', e => {
    const cell = e.target.closest && e.target.closest('.excel-grid td[data-coord]');
    if (!cell) return;
    const sheetName = App().getActiveSheet();
    const coord = cell.dataset.coord;
    for (const p of pivots()) {
      const pf = p.sheet === sheetName ? viewOf(p).filters : null; // this computer's filter fields
      if (!pf?.length) continue;
      const anchor = viewOf(p).anchor ? parseCoord(viewOf(p).anchor) : null;
      const loc = viewOf(p).location ? parseRange(viewOf(p).location) : null;
      if (!anchor && !loc) continue;
      const top = anchor ? anchor.row : loc.r1 - pf.length - 1;
      const left = anchor ? anchor.col : loc.c1;
      const index = pf.findIndex((f, i) => coord === `${indexToCol(left + 1)}${top + i}`);
      if (index < 0) continue;
      e.preventDefault();
      e.stopPropagation();
      openFieldMenu(cell, p, 'filters', pf[index].field);
      return;
    }
  }, true);

  // Excel-like filter menu of "Etiquetas de fila / columna" (and of page filters): pick the field, sort, check items
  function openFieldMenu(anchor, p, axis, onlyField) {
    closeItemFilter();
    const lay = mineOf(p); // this computer's layout (LAYOUT_PERSONAL)
    const axisFields = axis === 'rows' ? lay.rows.filter(f => f !== VALUES) : axis === 'cols' ? lay.cols.filter(f => f !== VALUES) : [onlyField];
    if (!axisFields.length) return;
    let field = onlyField || p._menuField && axisFields.includes(p._menuField) && p._menuField || axisFields[0];
    let records;
    try { records = readSource(p).records; } catch (err) { App().toast(err.message, true); return; }

    const build = () => {
      const map = new Map();
      for (const r of records) { const k = itemKey(r[field]); if (!map.has(k)) map.set(k, r[field]); }
      const items = [...map.values()].sort(compareItems);
      const view = mineOf(p); // this computer's filters
      const hidden = new Set(((view.hidden || {})[field] || []).map(itemKey));
      const filterDef = axis === 'filters' ? view.filters.find(f => f.field === field) : null;
      const selected = filterDef && filterDef.selected ? new Set(filterDef.selected.map(itemKey)) : null;
      // "keep only" rules (p.include) count too, so the checklist shows what is really visible
      const inc = (p.include || {})[field];
      const included = v => !inc || ((!inc.values || inc.values.some(x => itemKey(x) === itemKey(v))) && (!inc.prefix || String(v ?? '').trim().toUpperCase().startsWith(String(inc.prefix).toUpperCase())));
      const isOn = v => !hidden.has(itemKey(v)) && (!selected || selected.has(itemKey(v))) && included(v);
      const dir = (p.sort || {})[field];
      itemMenu.innerHTML = `
        ${axisFields.length > 1 ? `<label class="pv-menu-field">Seleccionar campo:
          <select data-field>${axisFields.map(f => `<option value="${escapeHtml(f)}"${f === field ? ' selected' : ''}>${escapeHtml(f)}</option>`).join('')}</select></label>` : `<div class="pv-item-title">${escapeHtml(field)}</div>`}
        ${axis !== 'filters' ? `<div class="pv-menu-sort">
          <button type="button" data-sort="ascending" class="${dir === 'ascending' ? 'on' : ''}">↑ Ordenar de A a Z</button>
          <button type="button" data-sort="descending" class="${dir === 'descending' ? 'on' : ''}">↓ Ordenar de Z a A</button>
        </div>` : ''}
        <button type="button" class="pv-menu-clear" data-clear>✕ Borrar filtro de "${escapeHtml(field)}"</button>
        <input type="search" class="af-search" placeholder="Buscar" />
        <div class="af-list">
          <label class="af-item af-all"><input type="checkbox" data-all /> (Seleccionar todo)</label>
          ${items.map((v, i) => `<label class="af-item" data-text="${escapeHtml(String(labelOf(p, field, v)).toLowerCase())}"><input type="checkbox" data-i="${i}" ${isOn(v) ? 'checked' : ''} /> ${escapeHtml(labelOf(p, field, v))}</label>`).join('')}
        </div>
        <div class="af-footer">
          <button type="button" class="af-ok" data-ok>Aceptar</button>
          <button type="button" class="af-cancel" data-cancel>Cancelar</button>
        </div>`;
      const boxes = () => [...itemMenu.querySelectorAll('[data-i]')];
      const all = itemMenu.querySelector('[data-all]');
      const visibleBoxes = () => boxes().filter(b => b.closest('.af-item')?.style.display !== 'none');
      const sync = () => { all.checked = boxes().every(b => b.checked); all.indeterminate = !all.checked && boxes().some(b => b.checked); };
      // Probando, Orders, Weeks x FechaProduccion and Dias, Distribuidor: INVENTARIO and INVENTARIO VIERNES can't both be checked (they would count
      // twice): checking one unchecks the other; (Seleccionar todo) and a list with both keep INVENTARIO
      const invPair = ONE_INV_PIVOTS.has(p.id) && field === 'Distribuidor';
      const invBox = name => boxes().find(b => String(items[Number(b.dataset.i)] ?? '').trim().toUpperCase() === name);
      const oneInv = changed => {
        if (!invPair) return;
        const inv = invBox('INVENTARIO'), vie = invBox('INVENTARIO VIERNES');
        if (!inv || !vie || !inv.checked || !vie.checked) return;
        (changed === vie ? inv : vie).checked = false;
      };
      oneInv(null);
      sync();
      all.addEventListener('change', () => { boxes().forEach(b => { if (b.closest('.af-item').style.display !== 'none') b.checked = all.checked; }); oneInv(null); sync(); });
      itemMenu.querySelector('.af-list').addEventListener('change', ev => { if (!ev.target.matches('[data-all]')) { oneInv(ev.target); sync(); } });
      itemMenu.querySelector('.af-search').addEventListener('input', ev => {
        const q = ev.target.value.trim().toLowerCase();
        itemMenu.querySelectorAll('.af-item:not(.af-all)').forEach(el => { el.style.display = !q || el.dataset.text.includes(q) ? '' : 'none'; });
      });
      const sel = itemMenu.querySelector('[data-field]');
      if (sel) sel.addEventListener('change', () => { field = sel.value; p._menuField = field; build(); });
      const apply = fn => {
        closeItemFilter();
        App().pushUndo([p.sheet]);
        fn();
        commit(p);
        if (panel && panelPivotId === p.id) openPanel(p);
      };
      // filters: only this computer
      const applyMine = fn => {
        closeItemFilter();
        changePersonal(p, fn);
        redrawMine(p);
        if (panel && panelPivotId === p.id) openPanel(p);
      };
      itemMenu.querySelectorAll('[data-sort]').forEach(b => b.addEventListener('click', () => apply(() => {
        p.sort = p.sort || {};
        p.sort[field] = b.dataset.sort;
      })));
      itemMenu.querySelector('[data-clear]').addEventListener('click', () => applyMine(w => {
        if (w.hidden) delete w.hidden[field];
        const f = w.filters.find(x => x.field === field);
        if (f) f.selected = null;
      }));
      itemMenu.querySelector('[data-cancel]').addEventListener('click', closeItemFilter);
      itemMenu.querySelector('[data-ok]').addEventListener('click', () => {
        const query = itemMenu.querySelector('.af-search').value.trim();
        // When searching, apply the visible results as the selected set. This
        // prevents hidden items from silently cancelling a search-based filter.
        const selectedBoxes = query ? visibleBoxes().filter(b => b.checked) : boxes().filter(b => b.checked);
        const selectedKeys = new Set(selectedBoxes.map(b => itemKey(items[Number(b.dataset.i)])));
        const on = selectedBoxes.map(b => items[Number(b.dataset.i)]);
        const off = query
          ? boxes().filter(b => !selectedKeys.has(itemKey(items[Number(b.dataset.i)]))).map(b => items[Number(b.dataset.i)])
          : boxes().filter(b => !b.checked).map(b => items[Number(b.dataset.i)]);
        if (!on.length) { App().toast('Elige al menos un elemento', true); return; }
        applyMine(w => {
          w.hidden = w.hidden || {};
          if (axis === 'filters') {
            let f = w.filters.find(x => x.field === field);
            if (!f) w.filters.push(f = { field, selected: null });
            delete w.hidden[field];
            f.selected = off.length ? on : null;
          } else if (off.length) w.hidden[field] = off;
          else delete w.hidden[field];
        });
      });
    };

    itemMenu = document.createElement('div');
    itemMenu.className = 'af-menu pv-item-menu pv-field-menu no-print';
    document.body.appendChild(itemMenu);
    build();
    const rect = anchor.getBoundingClientRect();
    itemMenu.style.left = `${Math.max(8, Math.min(window.innerWidth - 290, rect.left - 20))}px`;
    itemMenu.style.top = `${Math.max(8, Math.min(window.innerHeight - 480, rect.bottom + 4))}px`;
    setTimeout(() => {
      const away = ev => { if (itemMenu && !itemMenu.contains(ev.target)) { closeItemFilter(); document.removeEventListener('mousedown', away, true); } };
      document.addEventListener('mousedown', away, true);
    }, 0);
  }

  // re-render every pivot fed by `sourceSheet` (the source changed)
  function refreshAll(sourceSheet) {
    dropSourceCache(); // the caller changed the source
    let n = 0;
    const snap = snapCells(pivots().filter(p => !sourceSheet || p.source.sheet === sourceSheet).map(p => p.sheet));
    for (const p of pivots()) {
      if (sourceSheet && p.source.sheet !== sourceSheet) continue;
      if (!wb().sheets[p.sheet]) continue;
      try { renderPivot(p); App().markDirty(p.sheet); n++; } catch (err) { console.error('Tabla dinámica', p.name, err); }
    }
    if (n) { recalcOwn(snap); App().save(); }
    return n;
  }
  // the same without stopping the page (when the book is opened, or its source arrives by itself): one sheet
  // at a time, first the one on screen
  let soonTurn = 0;
  async function refreshSoon(sourceSheet) {
    const turn = ++soonTurn;
    const book = wb();
    const still = () => turn === soonTurn && wb() === book;
    const ready = async () => {
      await new Promise(resolve => setTimeout(resolve, 0));
      while (still() && (App().busy() || App().editing())) await new Promise(resolve => setTimeout(resolve, 60));
      return still();
    };
    if (!(await ready())) return;
    dropSourceCache();
    const names = [...new Set(pivots().filter(p => !sourceSheet || p.source.sheet === sourceSheet).map(p => p.sheet))];
    names.sort((a, b) => (b === App().getActiveSheet()) - (a === App().getActiveSheet()));
    for (const name of names) {
      if (!(await ready())) return;
      if (!wb().sheets[name]) continue;
      const snap = snapCells([name]);
      for (const p of pivots()) {
        if (p.sheet !== name || (sourceSheet && p.source.sheet !== sourceSheet)) continue;
        try { renderPivot(p); } catch (err) { console.error('Tabla dinámica', p.name, err); }
      }
      const changes = changedSince(snap);
      if (!changes || changes.length || redefined(snap, name)) App().markDirty(name);
      if (changes && !changes.length) continue;
      if (name === App().getActiveSheet() || !changes) recalcOwn(changes ? snap : undefined);
      else { ownRecalc = true; try { App().getEngine().recalculateCells(changes); } finally { ownRecalc = false; } }
    }
    if (still()) App().save();
  }

  // pivots whose source the server keeps (liveSource): drawn when the book is opened (the source may have
  // changed while nobody had it open, or the server just created the sheet)
  let liveWaiting = false;
  function refreshLive() {
    if (App().busy() || App().editing()) { // once, when the book is ready
      if (liveWaiting) return;
      liveWaiting = true;
      setTimeout(() => { liveWaiting = false; refreshLive(); }, 60);
      return;
    }
    liveBook = wb();
    const snap = snapCells(pivots().map(p => p.sheet));
    const drawn = new Set();
    let n = 0;
    for (const p of pivots()) {
      if (!p.liveSource || !wb().sheets[p.sheet] || !wb().sheets[p.source.sheet]) continue;
      try { renderPivot(p); drawn.add(p.sheet); } catch (err) { console.error('Tabla dinámica', p.name, err); }
    }
    if (drawn.size) { // saved only when something really changed
      const changes = changedSince(snap);
      for (const name of drawn) if (!changes || changes.some(c => c[0] === name) || redefined(snap, name)) { App().markDirty(name); n++; }
    }
    // this computer's own view (its filters / +/- / Corte Diario) over the shared output; nothing is saved
    let own = 0;
    for (const p of pivots()) {
      if (p.liveSource || !wb().sheets[p.sheet] || !wb().sheets[(p.source || {}).sheet]) continue;
      if (!personalOf(p) && corteOf(p) !== 'diario') continue;
      if (App().getWorkbookKey() === 'rvp' && p.source.sheet === 'Append') continue; // rvpsync.js draws them (refreshSoon)
      try { renderPivot(p); own++; } catch (err) { console.error('Tabla dinámica', p.name, err); }
    }
    if (n) { recalcOwn(snap); App().save(); }
    else if (own) recalcOwn(snap);
  }
  var liveBook = null; // the book refreshLive last drew
  (function refreshLiveOnLoad() {
    const app = App();
    if (!app || !app.getWorkbook || !app.getWorkbook() || app.busy()) { setTimeout(refreshLiveOnLoad, 500); return; }
    if (liveBook !== wb()) refreshLive(); // not already drawn by mauri:workbook-switch
  })();
  window.addEventListener('mauri:workbook-switch', () => setTimeout(refreshLive, 0));

  // ---------------------------------------------------------------- desglose panel (PANEL_PIVOTS)
  const fmtN = n => Math.round(n).toLocaleString('en-US');
  const txt = v => String(v ?? '').replace(/\s+/g, ' ').trim();
  function desglose(st, info) {
    const view = st.view;
    const rowField = (view.rows || [])[0];
    const colField = (view.cols || [])[0];
    const { records } = readSource(view);
    const kindOf = rec => (txt(rec.STATUS).toLowerCase() === 'requerimiento' ? 'req' : txt(rec.STATUS).toLowerCase().startsWith('inventario') ? 'inv'
      : txt(rec.Distribuidor).toUpperCase() === 'COMPRA' ? 'comp' : 'cor');
    // an opened day's cell (Probando): its product, its day and what that column counts
    const want = { inv: 'inv', invraw: 'inv', cor: 'cor', bot: 'cor', comp: 'comp', req: 'req' }[info.measure];
    const shown = flowerTotalView(view, records) || view; // the flower's row shows its real dif: its breakdown too
    const recs = reunionRecords(shown, records.filter(recordFilter(shown, st.cut))).filter(rec =>
      itemKey(rec[rowField]) === itemKey(info.flor) && itemKey(rec[colField]) === itemKey(info.week)
      && (info.product === undefined || itemKey(rec[(view.rows || [])[1]]) === itemKey(info.product))
      && (info.day === undefined || itemKey(rec[(view.cols || [])[1]]) === itemKey(info.day))
      && (!want || kindOf(rec) === want));
    const supply = new Map(); // Distribuidor -> { total, items: Map(label -> n) }
    const clients = new Map();
    let req = 0, firme = 0, estimado = 0;
    for (const rec of recs) {
      const t1 = Number(rec['Total Tallos 1']) || 0;
      const t2 = Number(rec['Total de tallos 2']) || 0;
      if (txt(rec.STATUS).toLowerCase() === 'requerimiento') {
        req += t2;
        if (/estimado/i.test(txt(rec['Status orden (Formula)']))) estimado += t2; else firme += t2;
        const c = txt(rec['Cust Name']) || '(sin cliente)';
        clients.set(c, (clients.get(c) || 0) + t2);
        continue;
      }
      if (!t1) continue;
      const d = txt(rec.Distribuidor).toUpperCase() || 'OTRO';
      const g = supply.get(d) || { total: 0, items: new Map() };
      g.total += t1;
      const name = txt(rec['Flor 123']) || txt(`${txt(rec.FLOR)} ${txt(rec['Flor Color'])}`);
      // with its grade when it has one (Inventario from POSCO, Corte / Compra from Plan de cosecha's Grado)
      const label = txt(rec.Grado) ? `${name}\u0001Grado ${txt(rec.Grado)}` : name;
      g.items.set(label, (g.items.get(label) || 0) + t1);
      supply.set(d, g);
    }
    // customers: Galleria / Walmart stores grouped under their chain, everyone else by full name
    const chains = new Map();
    const singles = [];
    for (const [name, n] of clients) {
      const chain = /^galleria/i.test(name) ? 'Galleria' : /^walmart/i.test(name) ? 'Walmart' : null;
      if (!chain) { singles.push({ name, n }); continue; }
      const c = chains.get(chain) || { name: chain, n: 0, stores: [] };
      c.n += n; c.stores.push({ name, n });
      chains.set(chain, c);
    }
    const custs = [...chains.values(), ...singles].sort((a, b) => b.n - a.n);
    const order = ['CORTE', 'COMPRA', 'INVENTARIO', 'INVENTARIO VIERNES'];
    const groups = [...supply.entries()].sort((a, b) => {
      const ia = order.indexOf(a[0]), ib = order.indexOf(b[0]);
      return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib) || a[0].localeCompare(b[0]);
    });
    const oferta = groups.reduce((s, [, g]) => s + g.total, 0);
    return { groups, oferta, req, firme, estimado, custs, dif: oferta - req };
  }
  function panelHtml(info, d, view) {
    const row = (l, n, cls = '') => `<div class="pv-dg-row ${cls}"><span>${l}</span><span>${n}</span></div>`;
    const when = info.day !== undefined ? labelOf(view, (view.cols || [])[1], info.day) : `Semana ${itemLabel(info.week)}`;
    const what = info.product !== undefined ? itemLabel(info.product) : itemLabel(info.flor);
    let h = `<div class="pv-dg-head"><span>${escapeHtml(what)} · ${escapeHtml(String(when))}${info.mname ? ` · ${escapeHtml(info.mname)}` : ''}</span>`
      + `<button type="button" class="pv-dg-close" title="Cerrar">×</button></div>`;
    for (const [dist, g] of d.groups) {
      h += row(escapeHtml(dist), fmtN(g.total), 'pv-dg-group');
      for (const [label, n] of [...g.items.entries()].sort((a, b) => b[1] - a[1])) {
        const [name, grado] = label.split('\u0001');
        h += row(`${escapeHtml(name)}${grado ? ` <em>${escapeHtml(grado)}</em>` : ''}`, fmtN(n), 'pv-dg-item');
      }
    }
    if (!d.groups.length) h += row(info.day !== undefined ? 'Sin oferta este día' : 'Sin oferta esta semana', '', 'pv-dg-item');
    h += '<div class="pv-dg-sep"></div>' + row('Oferta total', fmtN(d.oferta), 'pv-dg-group');
    h += row('Requerimiento', d.req ? `-${fmtN(d.req)}` : '0', 'pv-dg-group pv-dg-neg');
    h += row('FIRME', d.firme ? `-${fmtN(d.firme)}` : '0', 'pv-dg-item') + row('ESTIMADO', d.estimado ? `-${fmtN(d.estimado)}` : '0', 'pv-dg-item');
    if (d.custs.length) h += '<div class="pv-dg-sub">Por cliente</div>';
    for (const c of d.custs) {
      if (!c.stores) { h += row(escapeHtml(c.name), `-${fmtN(c.n)}`, 'pv-dg-item'); continue; }
      h += `<details class="pv-dg-chain"><summary>${row(`${escapeHtml(c.name)} (${c.stores.length} ${c.stores.length === 1 ? 'tienda' : 'tiendas'})`, `-${fmtN(c.n)}`, 'pv-dg-item')}</summary>`;
      for (const s of c.stores.sort((a, b) => b.n - a.n)) h += row(escapeHtml(s.name), `-${fmtN(s.n)}`, 'pv-dg-store');
      h += '</details>';
    }
    h += '<div class="pv-dg-sep"></div>' + row('dif', `${d.dif > 0 ? '+' : ''}${fmtN(d.dif)}`, `pv-dg-total ${d.dif < 0 ? 'pv-dg-neg' : 'pv-dg-pos'}`);
    return h;
  }
  let dgPanel = null;
  let dgOpen = null; // { id, coord }
  function closeDesglose() {
    if (dgPanel) dgPanel.remove();
    dgPanel = null;
    dgOpen = null;
    document.querySelectorAll('.excel-grid td.pv-dg-on').forEach(td => td.classList.remove('pv-dg-on'));
  }
  function openDesglose(id, coord, td) {
    const st = panelState[id];
    const info = st && st.cells[coord];
    if (!info) return false;
    let d;
    try { d = desglose(st, info); } catch (err) { App().toast(err.message, true); return false; }
    if (!dgPanel) {
      dgPanel = document.createElement('div');
      dgPanel.className = 'pv-dg-panel';
      dgPanel.addEventListener('click', e => { if (e.target.closest('.pv-dg-close')) closeDesglose(); });
      document.body.appendChild(dgPanel);
    }
    dgPanel.innerHTML = panelHtml(info, d, st.view);
    dgOpen = { id, coord };
    document.querySelectorAll('.excel-grid td.pv-dg-on').forEach(x => x.classList.remove('pv-dg-on'));
    if (td) td.classList.add('pv-dg-on');
    return true;
  }
  document.addEventListener('click', e => {
    const td = e.target.closest && e.target.closest('.excel-grid td[data-coord]');
    if (!td || e.target.closest('button')) return;
    const sheetName = App().getActiveSheet();
    const p = pivots().find(x => PANEL_PIVOTS.has(x.id) && x.sheet === sheetName);
    const st = p && panelState[p.id];
    // a flower's number opens it; any other cell (outside the table, a customer row, a 0 or empty) closes it
    const v = st && st.sheet === sheetName ? ((wb().sheets[sheetName].cells[td.dataset.coord] || {}).v) : null;
    if (st && st.cells[td.dataset.coord] && typeof v === 'number' && v !== 0) openDesglose(p.id, td.dataset.coord, td);
    else if (dgPanel) closeDesglose();
  });
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && dgPanel) closeDesglose(); });
  // Probando: double click on a Min types it; it is kept in the hidden "Productos" sheet (server /api/productos/min)
  // and goes on the Append Min right away on this page (the server rebuilds Append for the others)
  document.addEventListener('dblclick', async e => {
    const td = e.target.closest && e.target.closest('.excel-grid td[data-coord]');
    if (!td) return;
    const sheetName = App().getActiveSheet();
    const id = Object.keys(minState).find(k => minState[k].sheet === sheetName && minState[k].cells[td.dataset.coord]);
    if (!id) return;
    e.preventDefault();
    e.stopPropagation();
    const st = minState[id];
    const name = st.cells[td.dataset.coord];
    const now = (wb().sheets[sheetName].cells[td.dataset.coord] || {}).v;
    const typed = window.prompt(`Min de ${name}`, now === null || now === undefined ? '' : String(now));
    if (typed === null) return;
    const min = Number(String(typed).replace(/,/g, '').trim() || 0);
    if (!Number.isFinite(min) || min < 0) { App().toast('El Min debe ser un número de 0 en adelante', true); return; }
    try {
      const res = await fetch('/api/productos/min', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ producto: name, min }) });
      const out = await res.json().catch(() => ({}));
      if (!res.ok || !out.ok) { App().toast(out.error || 'No se pudo guardar el Min', true); return; }
    } catch (err) { App().toast('No se pudo guardar el Min (sin conexión)', true); return; }
    const src = wb().sheets[st.source];
    if (src) {
      const key = String(name).replace(/s+/g, ' ').trim().toUpperCase();
      src.reunionMin = { ...(src.reunionMin || {}) };
      if (min) src.reunionMin[key] = min; else delete src.reunionMin[key];
    }
    const p = pivots().find(x => x.id === id);
    if (p) { dropSourceCache(); renderPivot(p); App().markDirty(p.sheet); }
    App().toast(`Min de ${name}: ${min}`);
  }, true);
  // another sheet or book: the panel belongs to the table it came from
  window.addEventListener('mauri:workbook-switch', closeDesglose);
  setInterval(() => {
    if (!dgOpen) return;
    const st = panelState[dgOpen.id];
    if (!st || App().getActiveSheet() !== st.sheet) closeDesglose();
    else {
      const td = document.querySelector(`.excel-grid td[data-coord="${dgOpen.coord}"]`);
      if (td && !td.classList.contains('pv-dg-on')) td.classList.add('pv-dg-on');
    }
  }, 700);

  // Probando: "↺ Restablecer vista" (top bar, app.js) — this computer's view back to the start: every Distribuidor,
  // every flower (no unchecked items), all closed. Only this computer; nothing of the book changes
  const RESET_PIVOTS = new Set(['pv_probando', 'pv_weeks_orders']); // also Weeks x FechaProduccion Orders
  function resetView(sheetName) {
    const p = pivots().find(x => RESET_PIVOTS.has(x.id) && x.sheet === sheetName);
    if (!p) return;
    changePersonal(p, w => {
      w.filters = (p.filters || []).map(f => ({ field: f.field, selected: null }));
      w.hidden = {};
      w.collapsed = {};
      w.expanded = {};
      w.fieldLayout = null; // fields back to the book's layout
    });
    redrawMine(p);
    if (panel && panelPivotId === p.id) openPanel(p);
    App().toast('Vista restablecida');
  }

  // ---- the pivot of a sheet as THIS computer sees it, for the assistant (app.js sends it with each question):
  //   what the book on the server does not have (personal filters, Corte Diario, a simulation on screen).
  //   tabla: the table as drawn. registros: the rows that count in it, added up by campos and packed
  //   (each value is an index into its list in valores); agente.js groups them (tabla_en_pantalla).
  const ASIST_CAMPOS = ['Flor General (Formula)', 'Distribuidor', 'Semana Prod', 'STATUS', 'Cust Name', 'Fecha Produccion', 'Flor y Color', 'Descripcion'];
  const ASIST_MEDIDAS = ['Total Tallos 1', 'Total de tallos 2'];
  const ASIST_MAX = 600000; // characters: with more, the most detailed fields are left out
  function forAssistant(sheetName) {
    const p = pivots().find(x => x.sheet === sheetName);
    if (!p) return null;
    const mine = mineOf(p);
    const cut = corteOf(p) === 'diario';
    const { fields, records } = readSource(mine);
    const passed = records.filter(recordFilter(mine, cut));
    const data = reunionRecords(mine, passed);
    const label = v => String(itemLabel(v)).trim();
    const distinct = (recs, f) => [...new Map(recs.map(r => [itemKey(r[f]), label(r[f])])).values()];
    const filtros = [];
    for (const f of mine.filters || []) {
      if (!f.selected || !fields.includes(f.field)) continue;
      const on = new Set(f.selected.map(itemKey));
      filtros.push({ campo: f.field, incluye: f.selected.map(label).slice(0, 60), deja_fuera: distinct(records.filter(r => !on.has(itemKey(r[f.field]))), f.field).slice(0, 60) });
    }
    for (const [field, list] of Object.entries(mine.hidden || {})) {
      if (list && list.length && fields.includes(field)) filtros.push({ campo: field, deja_fuera: list.map(label).slice(0, 60) });
    }
    // both inventories picked: the table counts only Inventario (reunionRecords)
    const friday = recs => recs.some(r => String(r.Distribuidor ?? '').trim().toUpperCase() === 'INVENTARIO VIERNES');
    if (friday(passed) && !friday(data)) filtros.push({ campo: 'Distribuidor', deja_fuera: ['Inventario Viernes'], motivo: 'la tabla cuenta un solo inventario' });
    const round = n => Math.round(n * 100) / 100;
    const tabla = computeGrid(mine, cut).grid.map(row => {
      const out = [];
      for (let i = 0; i < (row || []).length; i++) { const v = row[i] && row[i].v; out.push(v == null ? '' : typeof v === 'number' ? round(v) : String(v).trim()); }
      while (out.length && out[out.length - 1] === '') out.pop();
      return out.join(' | ');
    }).filter(Boolean).join('\n').slice(0, 60000);
    const medidas = [...new Set([...(mine.values || []).map(v => v.field), ...ASIST_MEDIDAS])].filter(f => fields.includes(f));
    const pack = campos => {
      const valores = campos.map(() => []);
      const index = campos.map(() => new Map());
      const groups = new Map();
      for (const rec of data) {
        const ids = campos.map((f, i) => {
          const k = itemKey(rec[f]);
          if (!index[i].has(k)) { index[i].set(k, valores[i].length); valores[i].push(rec[f] == null ? null : typeof rec[f] === 'number' ? rec[f] : label(rec[f])); }
          return index[i].get(k);
        });
        const key = ids.join(',');
        let g = groups.get(key);
        if (!g) groups.set(key, g = ids.concat(medidas.map(() => 0)));
        medidas.forEach((m, i) => { g[campos.length + i] += Number(rec[m]) || 0; });
      }
      return { campos, medidas, valores, filas: [...groups.values()].map(g => g.map((n, i) => (i < campos.length ? n : round(n)))) };
    };
    let campos = [...new Set([...ASIST_CAMPOS.slice(0, 3), ...(mine.cols || []), ...ASIST_CAMPOS, ...(mine.rows || [])])].filter(f => f !== VALUES && f !== 'No.' && fields.includes(f));
    let registros = pack(campos);
    while (campos.length > 3 && JSON.stringify(registros).length > ASIST_MAX) { campos = campos.slice(0, -1); registros = pack(campos); }
    return {
      hoja: sheetName, corte: cut ? 'diario' : 'semanal', filtros,
      filas: (mine.rows || []).filter(f => f !== VALUES), columnas: (mine.cols || []).filter(f => f !== VALUES),
      desde_semana: mine.weekFrom && fields.includes(mine.weekFrom.field) ? currentWeek(mine) : null,
      flor_real: !!flowerTotalView(mine, records), // filtered by order: the flower's row keeps its real dif
      valores: (mine.values || []).map(v => v.name || v.field), tabla, registros
    };
  }

  window.MauriPivot = { refreshSoon, forAssistant, quiet, renderSheetsQuiet, resetView, onSelectionChange, onSheetRenamed, onSheetDeleted, renderPivot, computeGrid, pivotAt, openCreateDialog, cellExtra, refreshAll, sharedCellsFor, onRemoteCells };
})();
