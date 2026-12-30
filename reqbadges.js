// ============================================================================
// REQ EN PLAN DE COSECHA - small box inside each day / week cell with the Req of Reunion
//   * Sheets with a "Flor 123" column (row 4): each row's Flor 123 is a Reunion product
//   * Req comes from Reunion itself (its own engine), so it is exactly what Reunion shows:
//     sheet "Reunion", row = product, columns titled "Req" (row 2), date = the "Fecha" column before it
//   * Reunion only has a few days of Req columns: for every other production date in PegarData the
//     row's own Req formula (=SUMIFS(PegarData!N, PegarData!O, date, PegarData!U or E, $A)) is applied
//     to that date, and title rows (=+H5+H6...) add up their rows, so the boxes reach as far as PegarData
//   * Day columns: Sabado..Viernes (the sheet's week) and the days opened with + (weeks.js);
//     week columns (44, 45...): the sum of that week's Sat..Fri
//   * Recomputed every time Plan de cosecha is opened (also when switching from Reunion in the same page)
// ============================================================================

(function () {
  const { indexToCol, parseCoord } = window.ExcelUtils;
  const App = () => window.MauriApp;
  const HEADER_ROW = 4;
  const FIRST_ROW = 5;
  const DAY_HEADERS = ['SABADO', 'DOMINGO', 'LUNES', 'MARTES', 'MIERCOLES', 'JUEVES', 'VIERNES'];
  const EPOCH = Date.UTC(1899, 11, 30);

  const clean = v => String(v === undefined || v === null ? '' : v).replace(/\s+/g, ' ').trim();
  const norm = v => clean(v).toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
  const serialOf = d => Math.round((d.getTime() - EPOCH) / 86400000);
  const fmt = n => (Math.round(n * 100) / 100).toLocaleString('en-US');

  let req = null; // Map product -> Map(serial -> req)
  let reqDates = new Set();

  // Reunion already open in this page (its values are current, Cor typed a moment ago included);
  // otherwise it is downloaded and calculated here
  async function loadReq() {
    const app = App();
    let book = app && app.getCachedWorkbook ? app.getCachedWorkbook('reunion') : null;
    let value;
    if (book && book.sheets && book.sheets.Reunion) {
      value = (sheetName, coord) => {
        const cell = (book.sheets[sheetName] || { cells: {} }).cells[coord];
        return cell && !cell.e ? cell.v : null;
      };
    } else {
      const res = await fetch('/api/workbook?wb=reunion');
      if (!res.ok) throw new Error('No se pudo leer Reunion');
      book = await res.json();
      if (!book.sheets || !book.sheets.Reunion) return;
      const engine = new window.FormulaEngine(book);
      await new Promise(resolve => engine.recalculateSoon(resolve)); // in pieces: the page keeps answering
      value = (sheetName, coord) => engine.getCellValue(sheetName, coord);
    }
    const sheet = book.sheets.Reunion;
    const cells = sheet.cells;
    const dates = new Set();
    // Req columns: header "Req" in row 2; their date is the "Fecha" column just before
    const reqCols = [];
    for (let c = 2; c <= (sheet.maxCol || 80); c++) {
      if (norm((cells[`${indexToCol(c)}2`] || {}).v) === 'REQ') reqCols.push(c);
    }
    const map = new Map();
    let last = 3;
    for (const coord of Object.keys(cells)) {
      const m = /^A(\d+)$/.exec(coord);
      if (m && Number(m[1]) > last) last = Number(m[1]);
    }
    for (const c of reqCols) {
      const date = value('Reunion', `${indexToCol(c - 1)}3`);
      if (typeof date !== 'number') continue;
      const serial = Math.floor(date);
      dates.add(serial);
      for (let r = 3; r <= last; r++) {
        const name = norm((cells[`A${r}`] || {}).v);
        if (!name) continue;
        const v = value('Reunion', `${indexToCol(c)}${r}`);
        if (typeof v !== 'number') continue;
        if (!map.has(name)) map.set(name, new Map());
        const days = map.get(name);
        days.set(serial, (days.get(serial) || 0) + v);
      }
    }
    if (reqCols.length) extendFromPegarData(book, cells, indexToCol(reqCols[0]), last, value, map, dates);
    req = map;
    reqDates = dates;
  }

  // the days Reunion has no Req column for, with each row's own formula (see the header)
  const SUMIFS_RE = /^=\s*SUMIFS\(\s*PegarData!\$?([A-Z]+)\$?(\d+):\$?[A-Z]+\$?(\d+)\s*,\s*PegarData!\$?([A-Z]+)\$?\d+:\$?[A-Z]+\$?\d+\s*,\s*\$?[A-Z]+\$?\d+\s*,\s*PegarData!\$?([A-Z]+)\$?\d+:\$?[A-Z]+\$?\d+\s*,\s*\$?A\$?(\d+)\s*\)\s*$/i;
  function extendFromPegarData(book, cells, reqCol, last, value, map, dates) {
    if (!book.sheets.PegarData) return;
    const low = v => String(v === undefined || v === null ? '' : v).trim().toLowerCase();
    const indexes = new Map(); // one pass over PegarData per (sum, date, key columns, rows)
    const indexOf = (sumC, dateC, keyC, r1, r2) => {
      const id = [sumC, dateC, keyC, r1, r2].join('|');
      if (indexes.has(id)) return indexes.get(id);
      const byKey = new Map();
      for (let r = r1; r <= r2; r++) {
        const d = value('PegarData', `${dateC}${r}`);
        const key = low(value('PegarData', `${keyC}${r}`));
        if (typeof d !== 'number' || !key) continue;
        const n = value('PegarData', `${sumC}${r}`);
        const days = byKey.get(key) || new Map();
        days.set(d, (days.get(d) || 0) + (typeof n === 'number' ? n : 0));
        byKey.set(key, days);
      }
      indexes.set(id, byKey);
      return byKey;
    };
    const rowDays = new Map(); // Reunion row -> Map(serial -> req) for the extra days
    const allDates = new Set();
    for (let r = 3; r <= last; r++) {
      // "+SUMIFS(..., $A5&" ")" (same name with a trailing space) adds nothing here: keys are trimmed
      const m = SUMIFS_RE.exec(String((cells[`${reqCol}${r}`] || {}).f || '').replace(/\+\s*SUMIFS\([^()]*&\s*"\s+"\s*\)\s*$/i, ''));
      if (!m) continue;
      const [, sumC, r1, r2, dateC, keyC, aRow] = m;
      const days = indexOf(sumC, dateC, keyC, Number(r1), Number(r2)).get(low((cells[`A${aRow}`] || {}).v));
      const extra = new Map();
      for (const [d, n] of days || []) if (!dates.has(Math.floor(d))) extra.set(Math.floor(d), n);
      rowDays.set(r, extra);
    }
    for (const idx of indexes.values()) for (const ds of idx.values()) for (const d of ds.keys()) allDates.add(Math.floor(d));
    // title rows: =+H5+H6+... (only references to rows of the same Req column, added up)
    const titleRe = new RegExp(`^=\\s*\\+?\\s*${reqCol}\\d+(\\s*\\+\\s*${reqCol}\\d+)*\\s*$`);
    for (let r = 3; r <= last; r++) {
      const f = String((cells[`${reqCol}${r}`] || {}).f || '').replace(/\$/g, '');
      if (rowDays.has(r) || !titleRe.test(f)) continue;
      const extra = new Map();
      for (const ref of f.match(new RegExp(`${reqCol}(\\d+)`, 'g'))) {
        for (const [d, n] of rowDays.get(Number(ref.slice(reqCol.length))) || []) extra.set(d, (extra.get(d) || 0) + n);
      }
      rowDays.set(r, extra);
    }
    for (const [r, extra] of rowDays) {
      const name = norm((cells[`A${r}`] || {}).v);
      if (!name) continue;
      if (!map.has(name)) map.set(name, new Map());
      const days = map.get(name);
      for (const [d, n] of extra) days.set(d, (days.get(d) || 0) + n);
    }
    // every production day from the first to the last one in PegarData has data (zero when nothing)
    if (allDates.size) {
      const lo = Math.min(...allDates), hi = Math.max(...allDates);
      for (let d = lo; d <= hi; d++) dates.add(d);
    }
  }

  // per sheet: Flor 123 column, day columns (col -> serial) and week columns (col -> [serials])
  const layoutCache = new WeakMap();
  function layoutOf(sheetName, sheet) {
    let info = layoutCache.get(sheet);
    const sig = sheetName + '|' + JSON.stringify(Object.values((sheet.weekDays && sheet.weekDays.groups) || {}).map(g => g.week));
    if (info && info.sig === sig && info.weekDaysRef === sheet.weekDays && info.maxCol === sheet.maxCol) return info;
    info = { flor: null, days: new Map(), weeks: new Map(), weekDaysRef: sheet.weekDays, maxCol: sheet.maxCol, sig };
    const head = c => sheet.cells[`${indexToCol(c)}${HEADER_ROW}`];
    const m = /(\d{2})(\d{2})\D*$/.exec(clean(sheetName));
    const year = m ? 2000 + Number(m[1]) : new Date().getFullYear();
    const sheetWeek = m ? Number(m[2]) : null;
    const yearOf = w => (sheetWeek && w < sheetWeek - 26 ? year + 1 : year);
    const saturday = w => window.MauriWeeks.weekSaturday(yearOf(w), w);
    const weekSerials = w => { const s = serialOf(saturday(w)); return [0, 1, 2, 3, 4, 5, 6].map(i => s + i); };
    let firstWeek = null;
    for (let c = 1; c <= (sheet.maxCol || 60); c++) {
      const cell = head(c);
      if (!cell) continue;
      const h = norm(cell.v);
      if (h === 'FLOR 123') info.flor = indexToCol(c);
      if (!cell.f && Number.isInteger(cell.v) && cell.v >= 1 && cell.v <= 53) {
        if (firstWeek === null) firstWeek = cell.v;
        info.weeks.set(c, weekSerials(cell.v));
      }
    }
    // Sabado..Viernes columns belong to the sheet's own week (the first week column)
    if (firstWeek !== null) {
      const serials = weekSerials(firstWeek);
      for (let c = 1; c <= (sheet.maxCol || 60); c++) {
        const i = DAY_HEADERS.indexOf(norm((head(c) || {}).v));
        if (i >= 0) info.days.set(c, serials[i]);
      }
    }
    // days opened with + (weeks.js)
    for (const g of Object.values((sheet.weekDays && sheet.weekDays.groups) || {})) {
      const serials = weekSerials(g.week);
      g.cols.forEach((col, i) => info.days.set(parseCoord(`${col}1`).col, serials[i]));
    }
    layoutCache.set(sheet, info);
    return info;
  }

  function cellExtra(sheetName, r, c, sheet) {
    if (!req || r < FIRST_ROW || !/^\s*p\s*cosecha/i.test(sheetName)) return '';
    const info = layoutOf(sheetName, sheet);
    if (!info.flor) return '';
    let serials = null;
    if (info.days.has(c)) serials = [info.days.get(c)];
    else if (info.weeks.has(c)) serials = info.weeks.get(c);
    if (!serials) return '';
    const product = norm((sheet.cells[`${info.flor}${r}`] || {}).v);
    if (!product) return '';
    const days = req.get(product);
    const covered = serials.filter(s => reqDates.has(s));
    if (!covered.length) return ''; // Reunion does not reach these dates
    const total = days ? covered.reduce((s, x) => s + (days.get(x) || 0), 0) : 0;
    if (!total) return '';
    const isWeek = !info.days.has(c);
    const partial = covered.length < serials.length;
    const title = `Req de Reunion ${isWeek ? 'de la semana' : 'del día'}: ${fmt(total)}${partial ? ` (solo ${covered.length} de ${serials.length} días tienen datos en Reunion)` : ''}`;
    // yellow = week total, blue = a single day
    return `<span class="req-badge${isWeek ? ' week' : ''}${partial ? ' partial' : ''}" title="${title}">${fmt(total)}</span>`;
  }

  // the Req box takes room on the left: columns with boxes grow (on screen only) so the number still fits
  let measureCtx = null;
  function textWidth(text, font) {
    if (!measureCtx) measureCtx = document.createElement('canvas').getContext('2d');
    measureCtx.font = font;
    return measureCtx.measureText(text).width;
  }
  function minColPx(sheetName, sheet, c) {
    if (!req || !/^\s*p\s*cosecha/i.test(sheetName)) return 0;
    const info = layoutOf(sheetName, sheet);
    if (!info.flor || (!info.days.has(c) && !info.weeks.has(c))) return 0;
    const col = indexToCol(c);
    let need = 0;
    for (let r = FIRST_ROW; r <= (sheet.maxRow || 300); r++) {
      const badge = cellExtra(sheetName, r, c, sheet);
      if (!badge) continue;
      const reqText = 'R ' + badge.replace(/<[^>]+>/g, '');
      const value = App().cellDisplayText(sheetName, `${col}${r}`) || '';
      const w = textWidth(reqText, '700 9.5px Calibri, sans-serif') + 12 + textWidth(value, '11pt Calibri, sans-serif') + 14;
      if (w > need) need = w;
    }
    return Math.ceil(need);
  }

  // badges only: Plan de cosecha is repainted when the Req are ready (the newest request wins)
  let loading = 0;
  function refresh() {
    const ticket = ++loading;
    return loadReq().then(() => {
      const app = App();
      if (ticket === loading && app && app.getWorkbookKey() === 'cosecha') app.render();
    }).catch(err => console.error('Req de Reunion:', err));
  }
  window.MauriReq = { cellExtra, minColPx, reload: refresh };
  window.addEventListener('mauri:workbook-switch', e => { if (e.detail && e.detail.key === 'cosecha') refresh(); });
  if (App() && App().getWorkbookKey && App().getWorkbookKey() === 'cosecha' && App().getWorkbook()) refresh();
})();
