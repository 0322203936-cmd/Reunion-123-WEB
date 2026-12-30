// ============================================================================
// APP CONTROLLER - SISTEMA EXCEL REUNION 123
// ============================================================================

(function () {
  const { colToIndex, indexToCol, parseCoord } = window.ExcelUtils;

  let workbook = null;
  let engine = null;
  let activeSheet = 'Sheet1';
  let selectedCoord = 'A1';
  let selectionEndCoord = 'A1';
  let isDraggingSelection = false;
  // dragging over the row numbers / column letters selects whole rows / columns, like Excel
  let headerDrag = null; // { axis: 'row' | 'col', anchor: row number | column letters, lastRow, lastCol }
  let isDraggingFillHandle = false;
  let fillPreviewTargetCoord = null;
  let clipboardState = null; // { sheetName, minRow, maxRow, minCol, maxCol, isCut, grid, tsv }
  let inlineEditor = null;
  let staleRows = false; // values changed while a cell was being typed: redraw everything afterwards
  let zoomLevel = 100;
  let formatPainterActive = false;
  let formatPainterSource = null;

  // Undo / Redo history
  const undoStack = [];
  const redoStack = [];
  const MAX_HISTORY = 40;

  // DOM References
  const gridHead = document.getElementById('excelGridHead');
  const gridBody = document.getElementById('excelGridBody');
  const sheetCanvasWrapper = document.getElementById('sheetCanvasWrapper');
  const cellNameBox = document.getElementById('cellNameBox');
  const formulaInput = document.getElementById('formulaInput');
  const cellMetaBadge = document.getElementById('cellMetaBadge');
  const sheetTabsList = document.getElementById('sheetTabsList');
  document.getElementById('btnResetPivot')?.addEventListener('click', () => window.MauriPivot && window.MauriPivot.resetView(activeSheet));
  // tabs without a scrollbar (it cut them): the mouse wheel moves them sideways
  sheetTabsList.addEventListener('wheel', e => { if (!e.deltaX && e.deltaY) { sheetTabsList.scrollLeft += e.deltaY; e.preventDefault(); } }, { passive: false });

  // Format toolbar DOM references
  const btnPaste = document.getElementById('btnPaste');
  const btnCut = document.getElementById('btnCut');
  const btnCopy = document.getElementById('btnCopy');
  const fontFamilySelect = document.getElementById('fontFamilySelect');
  const fontSizeSelect = document.getElementById('fontSizeSelect');
  const btnGrowFont = document.getElementById('btnGrowFont');
  const btnShrinkFont = document.getElementById('btnShrinkFont');
  const btnBold = document.getElementById('btnBold');
  const btnItalic = document.getElementById('btnItalic');
  const btnUnderline = document.getElementById('btnUnderline');
  const btnStrike = document.getElementById('btnStrike');
  const btnFontColor = document.getElementById('btnFontColor');
  const btnFontColorMenu = document.getElementById('btnFontColorMenu');
  const fontColorMenu = document.getElementById('fontColorMenu');
  const fontColorSwatch = document.getElementById('fontColorSwatch');
  const btnFillColor = document.getElementById('btnFillColor');
  const btnFillColorMenu = document.getElementById('btnFillColorMenu');
  const fillColorMenu = document.getElementById('fillColorMenu');
  const fillColorSwatch = document.getElementById('fillColorSwatch');
  let lastFillColor = '#ffff00';
  let lastFontColor = '#c00000';
  const btnValignTop = document.getElementById('btnValignTop');
  const btnValignMiddle = document.getElementById('btnValignMiddle');
  const btnValignBottom = document.getElementById('btnValignBottom');
  const btnAlignLeft = document.getElementById('btnAlignLeft');
  const btnAlignCenter = document.getElementById('btnAlignCenter');
  const btnAlignRight = document.getElementById('btnAlignRight');
  const btnWrapText = document.getElementById('btnWrapText');
  const btnMergeCenter = document.getElementById('btnMergeCenter');
  const btnBorders = document.getElementById('btnBorders');
  const borderMenu = document.getElementById('borderMenu');
  const btnNumFmt = document.getElementById('btnNumFmt');
  const numFmtLabel = document.getElementById('numFmtLabel');
  const numFmtMenu = document.getElementById('numFmtMenu');
  const btnCurrencyFmt = document.getElementById('btnCurrencyFmt');
  const btnPercentFmt = document.getElementById('btnPercentFmt');
  const btnCommaFmt = document.getElementById('btnCommaFmt');
  const btnDecimalInc = document.getElementById('btnDecimalInc');
  const btnDecimalDec = document.getElementById('btnDecimalDec');
  const btnFormatPainter = document.getElementById('btnFormatPainter');
  const btnClearFormat = document.getElementById('btnClearFormat');

  // Which "apartado" (workbook) this page shows. The three workbooks now stay
  // in the same browser session so changing the top tabs does not reload the
  // complete Excel engine every time.
  const VALID_WB_KEYS = ['reunion', 'cosecha', 'rvp'];
  const wbFromUrl = () => {
    const value = new URLSearchParams(location.search).get('wb');
    return VALID_WB_KEYS.includes(value) ? value : 'reunion';
  };
  let WB_KEY = wbFromUrl();
  const LOCKED_SHEET = 'Reunion';
  let lockedSheetOpen = false; // sheet Reunion unlocked on this page (see REUNION BLOQUEADA)
  let lockToastAt = 0;
  let API_Q = `?wb=${WB_KEY}`;
  let BACKUP_KEY = WB_KEY === 'reunion' ? 'reunion123_workbook_backup' : `${WB_KEY}_workbook_backup`;
  const workbookCache = new Map();
  const workbookEngineCache = new Map();
  const workbookLoading = new Map();

  // ---- only what changed: every copy of a book (in memory and the one kept in this browser) knows the
  //   server's change number (rev) it is at. Opening / reloading asks the server only for what changed
  //   after it (a few cells, usually a few KB) instead of downloading the whole book.
  const bookRevs = new Map();           // key -> rev the copy in memory is at (at least)
  const BOOK_NAMES = { reunion: 'Reunion 123', cosecha: 'Plan de cosecha', rvp: 'Requerimiento Vs Proyeccion' };
  // false when the copy is clearly another book (its name is the name of a different one)
  function bookBelongsTo(book, key) {
    const name = book && book.workbookName;
    return !name || !Object.values(BOOK_NAMES).includes(name) || BOOK_NAMES[key] === name;
  }
  const BOOK_MAX_AGE = 4 * 24 * 3600 * 1000; // older copies are downloaded again (server.js LOG_KEEP_MS)
  function copyFresh(saved) {
    const at = Number(saved.headers.get('X-Stored-At')) || Date.parse(saved.headers.get('Date') || '') || 0;
    return Date.now() - at < BOOK_MAX_AGE;
  }
  function hasChanges(ch) {
    return Object.keys(ch.deltas || {}).length || Object.keys(ch.sheetData || {}).length || (ch.deleted || []).length;
  }
  // null: the server can't tell (restarted, copy too old...) and the whole book must be downloaded
  async function fetchChanges(key, rev) {
    const res = await fetch(`/api/workbook-changes?wb=${key}&since=${encodeURIComponent(rev)}`, { cache: 'no-store' });
    if (!res.ok) return null;
    const ch = await res.json();
    return ch && !ch.full && ch.rev ? ch : null;
  }
  // a book that is not on screen: changes applied as they are
  function applyChangesPlain(book, ch) {
    book.sheets = book.sheets || {};
    for (const name of ch.deleted || []) delete book.sheets[name];
    for (const [name, sheet] of Object.entries(ch.sheetData || {})) book.sheets[name] = sheet;
    for (const [name, delta] of Object.entries(ch.deltas || {})) {
      if (!book.sheets[name]) return false;
      window.SheetDelta.applyDelta(book.sheets[name], delta);
    }
    for (const k of ['workbookName', 'sheetOrder', 'tables', 'pivots']) if (ch.meta && ch.meta[k] !== undefined) book[k] = ch.meta[k];
    return true;
  }
  // the copy kept in this browser brought up to date with only what changed; null = download it whole
  async function bookFromCache(key) {
    const saved = await cachedBook(key);
    const rev = saved && saved.headers.get('X-Book-Rev');
    if (!rev || !copyFresh(saved)) return null;
    const ch = await fetchChanges(key, rev);
    if (!ch) return null;
    const book = await saved.json();
    if (!applyChangesPlain(book, ch)) return null;
    bookRevs.set(key, ch.rev);
    if (hasChanges(ch)) storeBookSoon(key);
    return book;
  }
  // the book in memory is saved in this browser (as the server has it, without this computer's
  // filters), quietly, so the next visit opens it at once and asks only for what changed after it
  const storeTimers = {};
  function storeBookSoon(key, delay = 4000) {
    clearTimeout(storeTimers[key]);
    storeTimers[key] = setTimeout(() => {
      const book = workbookCache.get(key);
      const rev = bookRevs.get(key);
      if (!book || !rev) return;
      if ([...progressiveSheets].some(id => id.startsWith(`${key}:`))) { storeBookSoon(key, delay); return; }
      const calc = workbookEngineCache.get(key);
      if (calc && calc.pending) { storeBookSoon(key, 1000); return; }
      // written a few thousand cells at a time: turning a whole book into text at once froze the page.
      // (a cell that changes meanwhile comes again from the server: the copy says it is at `rev`)
      const run = async () => {
        try {
          const pause = () => new Promise(resolve => setTimeout(resolve, 0));
          const { sheets: all, ...rest } = book;
          const parts = [JSON.stringify(rest).slice(0, -1), Object.keys(rest).length ? ',"sheets":{' : '"sheets":{'];
          let firstSheet = true;
          for (const name of Object.keys(all || {})) {
            if (!all[name]) continue;
            const { cells, ...props } = sharedView(all[name]);
            const head = JSON.stringify(props);
            parts.push(`${firstSheet ? '' : ','}${JSON.stringify(name)}:${head.slice(0, -1)}${head === '{}' ? '' : ','}"cells":{`);
            firstSheet = false;
            let text = '', n = 0, first = true;
            for (const coord of Object.keys(cells || {})) {
              const cell = JSON.stringify(cells[coord]);
              if (cell === undefined) continue;
              text += `${first ? '' : ','}${JSON.stringify(coord)}:${cell}`;
              first = false;
              if (++n % 4000 === 0) { parts.push(text); text = ''; await pause(); }
            }
            parts.push(text, '}}');
          }
          parts.push('}}');
          if (workbookCache.get(key) !== book) return; // replaced meanwhile: the new one is stored on its own
          await storeBook(key, new Response(new Blob(parts), { headers: { 'Content-Type': 'application/json', 'X-Book-Rev': rev, 'X-Stored-At': String(Date.now()) } }));
        } catch (e) { /* kept for the next time */ }
      };
      if (window.requestIdleCallback) window.requestIdleCallback(run, { timeout: 15000 });
      else run();
    }, delay);
  }
  // the open book brought up to date with only what changed (false = it must be downloaded whole)
  async function catchUpOpenBook(key) {
    const rev = bookRevs.get(key);
    if (!rev) return false;
    const ch = await fetchChanges(key, rev);
    if (!ch || key !== WB_KEY || !workbook) return false;
    const meta = {};
    for (const k of ['workbookName', 'sheetOrder', 'tables', 'pivots']) {
      if (ch.meta && ch.meta[k] !== undefined && JSON.stringify(ch.meta[k]) !== JSON.stringify(workbook[k])) meta[k] = ch.meta[k];
    }
    if (hasChanges(ch) || Object.keys(meta).length) {
      const whole = Object.keys(ch.sheetData || {});
      for (const name of whole) {
        const sheet = ch.sheetData[name];
        workbook.sheets[name] = sheet;
        applyPersonalFilters(key, name, sheet);
        learnSent(sheet, name);
      }
      if (whole.length) { remoteFull = true; dropUndoFor(new Set(whole)); }
      applyRemote({ deltas: ch.deltas || {}, sheets: [], deleted: ch.deleted || [], meta });
      storeBookSoon(key);
    }
    bookRevs.set(key, ch.rev);
    return true;
  }

  function setWorkbookKey(key) {
    WB_KEY = VALID_WB_KEYS.includes(key) ? key : 'reunion';
    lockedSheetOpen = false; // another book: Reunion locked again
    API_Q = `?wb=${WB_KEY}`;
    BACKUP_KEY = WB_KEY === 'reunion' ? 'reunion123_workbook_backup' : `${WB_KEY}_workbook_backup`;
  }

  function initialWorkbookPath(key) {
    if (key === 'cosecha') return 'data/cosecha_initial_workbook.json';
    if (key === 'rvp') return 'data/rvp_initial_workbook.json';
    return 'data/initial_workbook.json';
  }

  async function fetchWorkbookForKey(key) {
    const quick = await bookFromCache(key).catch(() => null);
    if (quick) return quick;
    let response = await fetch(`/api/workbook?wb=${key}`, { cache: 'no-store' });
    if (response.ok) {
      storeBook(key, response.clone()); // a later visit asks only for what changed after its rev
      const rev = response.headers.get('X-Book-Rev');
      if (rev) bookRevs.set(key, rev); else bookRevs.delete(key);
    }
    if (!response.ok) {
      response = await fetch(initialWorkbookPath(key), { cache: 'force-cache' });
    }
    if (!response.ok) throw new Error(`No se pudo cargar ${key}`);
    return response.json();
  }

  async function streamWorkbookForKey(key, handlers = {}) {
    const response = await fetch(`/api/workbook-stream?wb=${key}`, { cache: 'no-store' });
    if (!response.ok || !response.body) throw new Error(`No se pudo transmitir ${key}`);
    const reader = response.body.getReader();
    const decoder = new TextDecoder();
    let buffer = '';
    const consume = async text => {
      buffer += text;
      let newline;
      while ((newline = buffer.indexOf('\n')) >= 0) {
        const line = buffer.slice(0, newline).trim();
        buffer = buffer.slice(newline + 1);
        if (!line) continue;
        const record = JSON.parse(line);
        if (record.type === 'meta' && handlers.meta) await handlers.meta(record.workbook, record.totalSheets, record.rev);
        else if (record.type === 'sheet-start' && handlers.sheetStart) await handlers.sheetStart(record.name, record.sheet, record.totalCells);
        else if (record.type === 'sheet-cells' && handlers.sheetCells) await handlers.sheetCells(record.name, record.cells);
        else if (record.type === 'sheet-done' && handlers.sheetDone) await handlers.sheetDone(record.name);
        else if (record.type === 'done' && handlers.done) await handlers.done();
      }
    };
    while (true) {
      const part = await reader.read();
      if (part.done) break;
      await consume(decoder.decode(part.value, { stream: true }));
    }
    await consume(decoder.decode());
    if (buffer.trim()) {
      const record = JSON.parse(buffer.trim());
      if (record.type === 'done' && handlers.done) await handlers.done();
    }
  }

  function workbookReady(nextWorkbook, key) {
    const ready = nextWorkbook || { workbookName: key, sheetOrder: [], sheets: {} };
    if (!ready.sheetOrder || ready.sheetOrder.length === 0) {
      ready.sheetOrder = Object.keys(ready.sheets || {});
    }
    // learn what the server has, so even the first save of a sheet sends only what changed
    for (const [name, sheet] of Object.entries(ready.sheets || {})) {
      if (sentSheets.has(sheet)) continue;
      applyPersonalFilters(key, name, sheet);
      learnSent(sheet, name);
    }
    return ready;
  }

  // ---- personal filters: what each computer filters stays in that browser (localStorage). The sheet
  //   everybody shares keeps the filter buttons (filters[].ref) but not the choices (filters[].columns)
  //   nor the rows they hide (filterHiddenRows), so filtering "Isabela" here doesn't filter it elsewhere.
  const FILTERS_KEY = 'reunion123_filtros';
  function personalFilters() {
    try { return JSON.parse(localStorage.getItem(FILTERS_KEY) || '{}') || {}; } catch (e) { return {}; }
  }
  function rememberFilters(key, name, sheet) {
    const all = personalFilters();
    const mine = {};
    (sheet.filters || []).forEach((f, fi) => { if (f.columns && Object.keys(f.columns).length) mine[fi] = f.columns; });
    all[key] = all[key] || {};
    if (Object.keys(mine).length) all[key][name] = mine; else delete all[key][name];
    try { localStorage.setItem(FILTERS_KEY, JSON.stringify(all)); } catch (e) { /* kept for this visit only */ }
  }
  function applyPersonalFilters(key, name, sheet) {
    if (!sheet) return;
    if (!sheet.filters || !sheet.filters.length) { delete sheet.filterHiddenRows; return; }
    const mine = (personalFilters()[key] || {})[name] || {};
    sheet.filters.forEach((f, fi) => {
      if (mine[fi]) f.columns = JSON.parse(JSON.stringify(mine[fi]));
      else delete f.columns;
    });
    recomputeFilterHidden(sheet);
  }
  // the sheet as it is shared (saved / compared with the server): without this computer's filter
  function sharedView(sheet) {
    const view = { ...sheet };
    delete view.filterHiddenRows;
    const pivotCells = window.MauriPivot && window.MauriPivot.sharedCellsFor ? window.MauriPivot.sharedCellsFor(sheet) : null;
    if (pivotCells) {
      view.cells = { ...(sheet.cells || {}) };
      for (const [coord, cell] of Object.entries(pivotCells)) {
        if (cell === null) delete view.cells[coord]; else view.cells[coord] = cell;
      }
    }
    if (sheet.filters) view.filters = sheet.filters.map(({ columns, ...rest }) => rest);
    return view;
  }

  function prefetchWorkbook(key) {
    if (key === WB_KEY || workbookCache.has(key)) return Promise.resolve(workbookCache.get(key));
    if (workbookLoading.has(key)) return workbookLoading.get(key);
    const request = fetchWorkbookForKey(key)
      .then(next => {
        const ready = workbookReady(next, key);
        // Recalculate in the background so the click only has to swap the
        // already-loaded workbook and paint its current sheet.
        const warmEngine = new window.FormulaEngine(ready);
        warmEngine.recalculateSoon();
        workbookCache.set(key, ready);
        workbookEngineCache.set(key, warmEngine);
        return ready;
      })
      .catch(() => null)
      .finally(() => workbookLoading.delete(key));
    workbookLoading.set(key, request);
    return request;
  }

  function activateWorkbook(nextWorkbook, key) {
    if (!bookBelongsTo(nextWorkbook, key)) throw new Error(`El libro ${nextWorkbook.workbookName} no es ${key}`);
    setWorkbookKey(key);
    workbook = workbookReady(nextWorkbook, key);
    workbookCache.set(WB_KEY, workbook);
    // simulación de esta PC (sim.js): otra vez encima de la copia que se pone
    const simChanges = window.MauriSim ? window.MauriSim.prepare(workbook, WB_KEY) : [];
    if (window.MauriSim) window.MauriSim.renderBanner();
    if (workbook.workbookName) document.title = workbook.workbookName;

    const statusInfo = document.getElementById('statusFormulaInfo');
    if (statusInfo) statusInfo.textContent = `${workbook.workbookName || 'Reunion 123'} • Excel Engine Active`;

    const firstVisible = visibleSheets()[0] || workbook.sheetOrder[0] || 'Sheet1';
    activeSheet = workbook.activeSheet && workbook.sheets[workbook.activeSheet] && !workbook.sheets[workbook.activeSheet].hidden
      ? workbook.activeSheet : firstVisible;
    // Plan de cosecha always opens on its newest "P Cosecha" tab (the one before TD), not on whatever tab was left active
    if (WB_KEY === 'cosecha') {
      const newest = visibleSheets().filter(n => /^P\s*Cosecha/i.test(String(n).trim())).pop();
      if (newest) activeSheet = newest;
    }
    engine = workbookEngineCache.get(WB_KEY) || new window.FormulaEngine(workbook);
    const pend = pendingBg.get(WB_KEY);
    pendingBg.delete(WB_KEY);
    // first time: calculated in pieces while the page already answers (afterCalc draws the final values)
    let inPieces = true;
    if (!workbookEngineCache.has(WB_KEY)) { workbookEngineCache.set(WB_KEY, engine); engine.recalculateSoon(afterCalc(engine, workbook, true)); }
    else if (engine.pending && !pend && !simChanges.swap && !simChanges.length) engine.whenDone(afterCalc(engine, workbook, true));
    else inPieces = false;
    if (inPieces) { /* the simulation, if any, is already in the cells being calculated */ }
    else if (pend && pend.full) engine.recalculateAll();
    else if (pend && pend.changes.length) engine.recalculateCells(pend.changes); // changes that arrived in the background
    if (inPieces) { /* nothing else to calculate */ }
    else if (simChanges.swap) engine.recalculateAll();
    else if (simChanges.length && !(pend && pend.full)) engine.recalculateCells(simChanges);
    renderSheetTabs();
    renderSheet();
    selectCell('A1', false);
    connectLive();
    sheetTabsList.querySelector('.sheet-tab.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });

    document.querySelectorAll('.wb-switch [data-wb]').forEach(a => a.classList.toggle('active', a.dataset.wb === WB_KEY));
    const btnActualizarData = document.getElementById('btnActualizarData');
    if (btnActualizarData) btnActualizarData.hidden = WB_KEY !== 'reunion';
    const btnActualizarInventario = document.getElementById('btnActualizarInventario');
    if (btnActualizarInventario) btnActualizarInventario.hidden = WB_KEY !== 'reunion';
    const btnInventarioViernes = document.getElementById('btnActualizarInventarioViernes');
    if (btnInventarioViernes) btnInventarioViernes.hidden = WB_KEY !== 'reunion';
    // their "Última: ..." labels belong to those buttons: only in Reunion
    document.querySelectorAll('.update-last').forEach(el => { el.hidden = WB_KEY !== 'reunion'; });
    updateStatusMetrics();
    showCalculating();
    if (!engine.pending) window.dispatchEvent(new CustomEvent('mauri:workbook-switch', { detail: { key: WB_KEY } }));
  }

  // ---- calculation in pieces (formulaEngine.js recalculateSoon): the page answers meanwhile, with the values
  //   it had, and "Calculando…" in the status bar. What the user does that needs the final numbers (typing,
  //   copying, buttons, menus) finishes it first; moving around, selecting and scrolling do not.
  function showCalculating() {
    const el = document.getElementById('statusFormulaInfo');
    if (el) el.textContent = `${(workbook && workbook.workbookName) || 'Reunion 123'} • ${engine && engine.pending ? 'Calculando…' : 'Excel Engine Active'}`;
  }
  function afterCalc(eng, book, opened) {
    return () => {
      if (workbook !== book || engine !== eng) return; // another book is open now
      if (inlineEditor) staleRows = true; else renderSheet(); // drawn when the edit ends
      updateStatusMetrics();
      showCalculating();
      if (opened) window.dispatchEvent(new CustomEvent('mauri:workbook-switch', { detail: { key: WB_KEY } }));
    };
  }
  function recalcSoon() {
    engine.recalculateSoon(afterCalc(engine, workbook, false));
    showCalculating();
  }
  const MOVE_KEYS = new Set(['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'PageUp', 'PageDown', 'Home', 'End', 'Shift', 'Control', 'Alt', 'Meta', 'CapsLock']);
  const settleNow = () => { if (engine && engine.pending) engine.settle(); };
  window.addEventListener('keydown', e => { if (!MOVE_KEYS.has(e.key)) settleNow(); }, true);
  window.addEventListener('mousedown', e => {
    if (!engine || !engine.pending) return;
    const t = e.target.closest ? e.target : null;
    const free = t && !t.closest('button, input, select, textarea, .cell-fill-handle') && t.closest('#spreadsheetViewport');
    const tabs = t && e.button === 0 && t.closest('#sheetTabsList, .wb-switch');
    if ((free && e.button === 0) || tabs) return;
    settleNow();
  }, true);
  for (const type of ['dblclick', 'contextmenu', 'copy', 'cut', 'paste', 'drop', 'change']) window.addEventListener(type, settleNow, true);
  let actualizarDataPollTimer = null;
  let actualizarDataPollInFlight = false;
  const actualizarDataNoticeKey = 'reunion123_actualizar_data_notice';
  let actualizarInventarioPollTimer = null;
  let actualizarInventarioPollInFlight = false;
  const actualizarInventarioNoticeKey = 'reunion123_actualizar_inventario_notice';

  // ---- instant start: the last copy of the book kept in the browser (Cache Storage) is shown at once,
  //   read-only, while the server is asked whether it changed (ETag). Unchanged: nothing is downloaded.
  //   Changed: the new copy replaces it, keeping the sheet, selection and scroll.
  const BOOK_CACHE = 'reunion123-books';
  const bookUrl = key => `/api/workbook?wb=${key}`;
  async function cachedBook(key) {
    try { return (await (await caches.open(BOOK_CACHE)).match(bookUrl(key))) || null; } catch (e) { return null; }
  }
  async function storeBook(key, response) {
    try { await (await caches.open(BOOK_CACHE)).put(bookUrl(key), response); } catch (e) { /* storage unavailable */ }
  }
  let staleView = false;
  const streamingBooks = new Set(); // books still arriving sheet by sheet: nothing that reads other sheets runs yet
  function setStale(on) {
    staleView = on;
    document.body.classList.toggle('wb-stale', on);
    showCalculating(); // no notice: it updates quietly
  }
  // While the copy shown is not confirmed with the server yet ("Actualizando datos…"): values can be
  // typed (only those cells are sent, and they are put back on top of the new copy when it arrives);
  // what depends on how the whole sheet looks waits a few seconds: rows, tabs, sorting, undo, big pastes.
  const STALE_MAX_CELLS = 50;
  const editsWhileStale = new Map(); // sheet -> Set(coord) typed on the copy being confirmed
  const progressiveSheets = new Set();
  const progressiveSheetId = (key, name) => `${key}:${name}`;
  function waitWhileUpdating(cells = Infinity) {
    if (progressiveSheets.has(progressiveSheetId(WB_KEY, activeSheet))) {
      showToast('Espera unos segundos: la hoja todavía se está cargando', true);
      return true;
    }
    if (!staleView || cells <= STALE_MAX_CELLS) return false;
    showToast('Espera unos segundos: se está actualizando el libro', true);
    return true;
  }
  window.addEventListener('keydown', e => {
    const k = e.key.toLowerCase();
    if (!staleView || !(e.ctrlKey || e.metaKey) || (k !== 'z' && k !== 'y')) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    waitWhileUpdating();
  }, true);
  for (const type of ['cut', 'drop']) {
    window.addEventListener(type, e => { if (staleView) { e.preventDefault(); e.stopImmediatePropagation(); waitWhileUpdating(); } }, true);
  }
  // the new copy arrived: what was typed meanwhile goes on top of it and is sent once more (same values)
  async function replaceWithFresh(fresh, key = WB_KEY) {
    await flushPendingSave();
    if (key !== WB_KEY) return false; // the page changed book meanwhile: this copy is not for the open one
    const kept = [];
    for (const [name, coords] of editsWhileStale) {
      const from = workbook.sheets[name], to = fresh.sheets && fresh.sheets[name];
      if (!from || !to) continue;
      const cells = {};
      for (const c of coords) {
        if (from.cells[c] === undefined) { delete to.cells[c]; cells[c] = null; }
        else { to.cells[c] = JSON.parse(JSON.stringify(from.cells[c])); cells[c] = to.cells[c]; }
      }
      kept.push([name, cells]);
    }
    editsWhileStale.clear();
    replaceWorkbookKeepingView(fresh);
    if (!kept.length) return true;
    saving = saving.then(() => fetch(`/api/workbook?wb=${key}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json', 'X-Client-Id': CLIENT_ID },
      body: JSON.stringify({ deltas: Object.fromEntries(kept.map(([n, cells]) => [n, { cells }])) })
    })).catch(() => showToast('No se pudo confirmar lo capturado mientras se actualizaba; vuelve a capturarlo', true));
    return true;
  }
  function replaceWorkbookKeepingView(fresh) {
    // the undo history belongs to the copy being replaced: undoing over the new one could delete
    // tabs (or cells) that the old copy didn't have
    undoStack.length = 0;
    redoStack.length = 0;
    updateUndoRedoButtons();
    const keepSheet = activeSheet;
    const keepCoord = selectedCoord;
    const vp = document.getElementById('spreadsheetViewport');
    const keepScroll = [vp.scrollTop, vp.scrollLeft];
    workbookEngineCache.delete(WB_KEY);
    activateWorkbook(fresh, WB_KEY);
    if (keepSheet !== activeSheet && workbook.sheets[keepSheet] && !workbook.sheets[keepSheet].hidden) switchSheet(keepSheet);
    vp.scrollTop = keepScroll[0];
    vp.scrollLeft = keepScroll[1];
    if (keepCoord) selectCell(keepCoord, false, false);
  }
  async function loadFirstWorkbook() {
    const key = WB_KEY;
    const cached = await cachedBook(key);
    let shown = false;
    if (cached) {
      try {
        activateWorkbook(await cached.clone().json(), key);
        shown = true;
        // the copy of this browser knows its rev: only what changed after it is asked for. The
        // "Actualizando datos…" notice shows only if that takes long.
        const rev = cached.headers.get('X-Book-Rev');
        if (rev && copyFresh(cached)) {
          bookRevs.set(key, rev);
          staleView = true;
          const notice = setTimeout(() => { if (staleView) setStale(true); }, 900);
          const caught = await catchUpOpenBook(key).catch(() => false);
          clearTimeout(notice);
          if (caught) {
            setStale(false);
            editsWhileStale.clear();
            preloadOtherBooks();
            return;
          }
        }
        bookRevs.delete(key);
        setStale(true);
      } catch (e) { shown = false; }
    }
    let streamRev = '';
    let streamNames = null;

    let resolveFirstSheet;
    const firstSheetReady = new Promise(resolve => { resolveFirstSheet = resolve; });
    if (shown) resolveFirstSheet();
    const statusInfo = document.getElementById('statusFormulaInfo');

    streamingBooks.add(key);
    const stream = streamWorkbookForKey(key, {
      meta: async (meta, totalSheets, rev) => {
        streamRev = rev || '';
        streamNames = new Set(Object.keys(meta.sheets || {}));
        if (!shown) {
          activateWorkbook(meta, key);
          // a sheet that has not arrived yet is as closed as the one arriving: typing there would be lost, and
          // undoing it would delete the cell's real value
          for (const name of streamNames) progressiveSheets.add(progressiveSheetId(key, name));
          setStale(true);
          shown = true;
        } else if (workbookCache.get(key)) {
          const book = workbookCache.get(key);
          for (const k of ['workbookName', 'sheetOrder', 'tables', 'pivots']) {
            if (meta[k] !== undefined) book[k] = meta[k];
          }
          for (const [name, sheet] of Object.entries(meta.sheets || {})) {
            if (!book.sheets[name]) book.sheets[name] = sheet;
          }
          renderSheetTabs();
        }
      },
      sheetStart: async (name, sheet) => {
        const book = workbookCache.get(key);
        if (!book) return;
        forgetSent([name], book);
        applyPersonalFilters(key, name, sheet);
        book.sheets[name] = sheet;
        progressiveSheets.add(progressiveSheetId(key, name));
        if (key === WB_KEY && name === activeSheet) renderSheet();
      },
      sheetCells: async (name, cells) => {
        const book = workbookCache.get(key);
        const sheet = book && book.sheets[name];
        if (!sheet) return;
        Object.assign(sheet.cells || (sheet.cells = {}), cells || {});
        if (key === WB_KEY && name === activeSheet) {
          renderSheet();
          selectCell('A1', false);
          resolveFirstSheet();
        }
      },
      sheetDone: async (name) => {
        const book = workbookCache.get(key);
        const sheet = book && book.sheets[name];
        if (sheet) {
          if (sheet.filters && sheet.filters.length) recomputeFilterHidden(sheet);
          learnSent(sheet, name);
        }
        progressiveSheets.delete(progressiveSheetId(key, name));
        if (key === WB_KEY && name === activeSheet) {
          staleView = false;
          document.body.classList.remove('wb-stale');
          renderSheet();
          if (statusInfo) statusInfo.textContent = `${book.workbookName || 'Reunion 123'} • Excel Engine Active`;
        }
      },
      done: async () => {
        const book = workbookCache.get(key);
        if (!book) return;
        streamingBooks.delete(key);
        // sheets of the browser's old copy that the server no longer has
        if (streamNames) for (const name of Object.keys(book.sheets || {})) if (!streamNames.has(name)) delete book.sheets[name];
        const readyEngine = new window.FormulaEngine(book);
        workbookEngineCache.set(key, readyEngine);
        if (key !== WB_KEY) readyEngine.recalculateSoon();
        else {
          workbook = book;
          engine = readyEngine; // what is typed meanwhile already goes to this one
          readyEngine.recalculateSoon(afterCalc(readyEngine, book, true));
          staleView = false;
          document.body.classList.remove('wb-stale');
          editsWhileStale.clear();
          renderSheetTabs();
          showCalculating();
        }
        if (streamRev) { bookRevs.set(key, streamRev); storeBookSoon(key, 1500); }
        else bookRevs.delete(key);
      }
    }).catch(async error => {
      streamingBooks.delete(key);
      if (shown) {
        for (const id of [...progressiveSheets]) if (id.startsWith(`${key}:`)) progressiveSheets.delete(id);
        setStale(false);
        if (statusInfo) statusInfo.textContent = `${(workbook && workbook.workbookName) || 'Reunion 123'} • Excel Engine Active`;
        return;
      }
      const fallback = await fetchWorkbookForKey(key);
      activateWorkbook(fallback, key);
      setStale(false);
      resolveFirstSheet();
    });

    // The active sheet becomes interactive as soon as its streamed chunk arrives; the remaining
    // sheets and the formula engine continue rebuilding in the background.
    await firstSheetReady;
    void stream;
    void preloadOtherBooks();
  }

  // ---- live sync: what other computers change in this book shows up here within a second or two
  //   ("live" events from /api/events: cells as deltas, whole sheets to fetch, sheet order / pivots;
  //   "reload": the whole book was replaced, e.g. Actualizar Data)
  const CLIENT_ID = Math.random().toString(36).slice(2) + Date.now().toString(36);
  let liveSource = null;
  let liveKey = null;
  let liveConnectedOnce = false;
  // ---- books opened earlier in this page stay up to date in the background: the live connection also
  //   follows them and their small changes are applied to the copy in memory, so going back to them
  //   needs no download. Anything uncertain (a dropped connection, whole sheets, "reload", a book never
  //   followed) makes it be checked with the server when it is opened, as before.
  const trackedBooks = new Set();  // followed without gaps since they were last open
  const staleBooks = new Set();    // must be checked with the server when opened
  const pendingBg = new Map();     // key -> { changes: [[sheet, coord]], full } recalculated when opened
  const checkingBooks = new Set(); // preloaded books being confirmed with the server
  let remoteRenderTimer = null;
  // what other people changed since the last render: only those cells are recalculated
  // (remoteChanges), unless something structural arrived (remoteFull)
  let remoteChanges = [];
  let remoteFull = false;
  let remoteRedraw = false; // sheet properties changed (sizes, styles, freeze...): draw the whole sheet
  let remoteWaitSince = 0;
  // the user moving around (keys, clicks, wheel): remote changes are drawn in the next pause
  let lastInteraction = 0;
  for (const type of ['keydown', 'mousedown', 'wheel']) {
    window.addEventListener(type, () => { lastInteraction = performance.now(); }, { capture: true, passive: true });
  }
  // sheet properties that never change a formula's result
  const LAYOUT_PROPS = new Set(['colWidths', 'rowHeights', 'maxRow', 'maxCol', 'freeze', 'styleBounds', 'defaultStyle', 'merges', 'condFormats', 'images', 'pivotAreas']);
  // other modules (Cor, Append) listen on this same connection instead of opening their own
  const liveHandlers = [];
  window.MauriEvents = {
    on(event, fn) {
      liveHandlers.push([event, fn]);
      if (liveSource) liveSource.addEventListener(event, fn);
    }
  };
  function connectLive() {
    const also = [...workbookCache.keys()].filter(k => k !== WB_KEY && VALID_WB_KEYS.includes(k)).sort();
    const sig = `${WB_KEY}|${also.join(',')}`;
    if (liveSource && liveKey === sig) return;
    // the old connection stays open until the new one is: no event is lost in between (one that arrives
    // on both is applied twice, which changes nothing)
    const previous = liveSource;
    liveKey = sig;
    liveConnectedOnce = false;
    const es = new EventSource(`/api/events?wb=${WB_KEY}&client=${CLIENT_ID}${also.length ? `&also=${also.join(',')}` : ''}`);
    liveSource = es;
    for (const [event, fn] of liveHandlers) es.addEventListener(event, fn);
    es.addEventListener('live', e => {
      try {
        const data = JSON.parse(e.data);
        if (data.wb && data.wb !== WB_KEY) applyBackground(data.wb, data);
        else applyRemote(data);
      } catch (err) { console.error('live', err); }
    });
    es.addEventListener('reload', e => {
      let wb = null;
      try { wb = JSON.parse(e.data).wb; } catch (err) { /* old server: the open book */ }
      if (wb && wb !== WB_KEY) { staleBooks.add(wb); return; }
      reloadFromServer().catch(err => console.error('reload', err));
    });
    es.addEventListener('append', () => { if (WB_KEY !== 'rvp') staleBooks.add('rvp'); }); // open RVP: rvpsync.js
    es.onopen = () => {
      if (previous && previous !== es) previous.close();
      if (liveConnectedOnce) {
        // back after a connection drop: something may have been missed
        trackedBooks.clear();
        reloadFromServer().catch(() => {});
      }
      liveConnectedOnce = true;
    };
    es.onerror = () => {
      if (es.readyState !== EventSource.CLOSED) return; // the browser retries by itself (onopen above)
      trackedBooks.clear();
      if (liveSource === es) { liveSource = null; setTimeout(connectLive, 3000); }
    };
  }

  // a change of a book that is not the open one: applied to its copy in memory
  function applyBackground(key, data) {
    const book = workbookCache.get(key);
    if (!book || !book.sheets) return;
    if (!trackedBooks.has(key)) { if (checkingBooks.has(key)) staleBooks.add(key); return; } // checked when opened
    const pend = pendingBg.get(key) || { changes: [], full: false };
    pendingBg.set(key, pend);
    for (const [name, delta] of Object.entries(data.deltas || {})) {
      const sheet = book.sheets[name];
      if (!sheet) { staleBooks.add(key); continue; }
      const sent = sentSheets.get(sheet);
      if (delta.cells) {
        window.SheetDelta.applyDelta(sheet, { cells: delta.cells });
        for (const [coord, cell] of Object.entries(delta.cells)) {
          pend.changes.push([name, coord]);
          if (sent) { if (cell === null) sent.snap.known.delete(coord); else sent.snap.known.set(coord, JSON.stringify(cell)); }
        }
      }
      if (delta.props || delta.removed) {
        window.SheetDelta.applyDelta(sheet, { props: delta.props, removed: delta.removed });
        if (sent) {
          for (const [k, v] of Object.entries(delta.props || {})) sent.snap.knownProps.set(k, JSON.stringify(v));
          for (const k of delta.removed || []) sent.snap.knownProps.delete(k);
        }
        if ('filters' in (delta.props || {}) || 'filterHiddenRows' in (delta.props || {}) || (delta.removed || []).includes('filterHiddenRows')) {
          applyPersonalFilters(key, name, sheet);
        }
        if (Object.keys(delta.props || {}).concat(delta.removed || []).some(k => !LAYOUT_PROPS.has(k))) pend.full = true;
      }
    }
    for (const name of Object.keys(data.deltas || {})) {
      const sheet = book.sheets[name];
      if (sheet && sheet.filters && sheet.filters.length) recomputeFilterHidden(sheet);
    }
    if ((data.sheets || []).length || (data.deleted || []).length) staleBooks.add(key); // whole sheets: checked when opened
    if (data.meta) {
      for (const k of ['workbookName', 'sheetOrder', 'tables', 'pivots']) if (data.meta[k] !== undefined) book[k] = data.meta[k];
      if (data.meta.tables !== undefined) pend.full = true;
    }
  }
  // undo must not bring back an old copy over what someone else changed meanwhile
  function dropUndoFor(names) {
    if (!names.size) return;
    const touches = snap => Object.keys(snap.saved).concat(Object.keys(snap.cells || {})).some(n => names.has(n));
    for (const stack of [undoStack, redoStack]) {
      for (let i = stack.length - 1; i >= 0; i--) if (touches(stack[i])) stack.splice(i, 1);
    }
    updateUndoRedoButtons();
  }
  function applyRemote(data) {
    if (!workbook) return;
    // simulación (sim.js): fuera lo simulado, entran los datos reales, y se vuelve a poner encima
    const simOn = !!(window.MauriSim && window.MauriSim.active());
    if (simOn) { remoteChanges.push(...window.MauriSim.beforeRemote(workbook, WB_KEY)); remoteRedraw = true; }
    const changed = new Set();
    const editing = inlineEditor ? inlineEditor.coord : null;
    for (const [name, delta] of Object.entries(data.deltas || {})) {
      const sheet = workbook.sheets[name];
      if (!sheet) { fetchRemoteSheet(name); continue; }
      const mine = touchedCells.get(name); // typed here and not saved yet: those cells stay as typed
      const sent = sentSheets.get(sheet);
      if (delta.cells) {
        const cells = {};
        for (const [coord, cell] of Object.entries(delta.cells)) {
          if ((mine && mine.has(coord)) || (name === activeSheet && coord === editing)) continue;
          cells[coord] = cell;
          remoteChanges.push([name, coord]);
          if (sent) { if (cell === null) sent.snap.known.delete(coord); else sent.snap.known.set(coord, JSON.stringify(cell)); }
        }
        window.SheetDelta.applyDelta(sheet, { cells });
      }
      if (delta.props || delta.removed) {
        if (Object.keys(delta.props || {}).concat(delta.removed || []).some(k => !LAYOUT_PROPS.has(k))) remoteFull = true;
        remoteRedraw = true;
        window.SheetDelta.applyDelta(sheet, { props: delta.props, removed: delta.removed });
        if (sent) {
          for (const [k, v] of Object.entries(delta.props || {})) sent.snap.knownProps.set(k, JSON.stringify(v));
          for (const k of delta.removed || []) sent.snap.knownProps.delete(k);
        }
        // a page that still shares its filter must not change this computer's own filter
        if ('filters' in (delta.props || {}) || 'filterHiddenRows' in (delta.props || {}) || (delta.removed || []).includes('filterHiddenRows')) {
          applyPersonalFilters(WB_KEY, name, sheet);
        }
      }
      changed.add(name);
    }
    for (const name of data.sheets || []) { changed.add(name); fetchRemoteSheet(name); }
    for (const name of data.deleted || []) { changed.add(name); delete workbook.sheets[name]; remoteFull = true; }
    for (const name of changed) {
      const sheet = workbook.sheets[name];
      if (sheet && sheet.filters && sheet.filters.length) recomputeFilterHidden(sheet);
    }
    if (data.meta) {
      for (const k of ['workbookName', 'sheetOrder', 'tables', 'pivots']) if (data.meta[k] !== undefined) workbook[k] = data.meta[k];
      if (data.meta.tables !== undefined) remoteFull = true;
    }
    // a pivot this computer shows with "Corte Diario": drawn again over the weekly output that arrived
    if (window.MauriPivot && window.MauriPivot.onRemoteCells && window.MauriPivot.onRemoteCells([...changed])) remoteRedraw = true;
    dropUndoFor(changed);
    if (simOn) remoteChanges.push(...window.MauriSim.afterRemote(workbook, WB_KEY));
    scheduleRemoteRender();
  }
  async function fetchRemoteSheet(name) {
    const key = WB_KEY;
    const res = await fetch(`/api/sheet?wb=${key}&name=${encodeURIComponent(name)}`, { cache: 'no-store' });
    if (!res.ok || key !== WB_KEY) return;
    const sheet = await res.json();
    workbook.sheets[name] = sheet;
    applyPersonalFilters(key, name, sheet);
    if (sheet.filters && sheet.filters.length) recomputeFilterHidden(sheet);
    learnSent(sheet, name);
    if (window.MauriSim && window.MauriSim.active()) window.MauriSim.reapply(workbook, key);
    if (window.MauriPivot && window.MauriPivot.onRemoteCells) window.MauriPivot.onRemoteCells([name]);
    remoteFull = true;
    scheduleRemoteRender();
  }
  function scheduleRemoteRender() {
    clearTimeout(remoteRenderTimer);
    if (!remoteWaitSince) remoteWaitSince = performance.now();
    remoteRenderTimer = setTimeout(() => {
      if (inlineEditor) { scheduleRemoteRender(); return; } // never interrupt someone typing
      if (engine && engine.pending) { scheduleRemoteRender(); return; } // the book is still being calculated
      // while the user moves around, wait for a pause (at most ~3 s)
      const now = performance.now();
      if (now - lastInteraction < 400 && now - remoteWaitSince < 3000) { scheduleRemoteRender(); return; }
      remoteWaitSince = 0;
      if (!workbook.sheets[activeSheet] || workbook.sheets[activeSheet].hidden) activeSheet = visibleSheets()[0] || activeSheet;
      const changes = remoteChanges;
      remoteChanges = [];
      const full = remoteFull;
      const redraw = remoteRedraw;
      remoteFull = remoteRedraw = false;
      if (full) { recalcSoon(); renderSheetTabs(); return; } // drawn when it ends
      const affected = engine.recalculateCells(changes);
      renderSheetTabs();
      if (redraw) renderSheet(); else refreshValues(affected);
      updateStatusMetrics();
    }, 150);
  }
  // A book kept in memory from an earlier visit can be behind: its changes (other people, the Cor
  // written from Reunion) only arrive while it is open. It is shown at once, read-only, while the server
  // says whether it changed (ETag: nothing is downloaded when it didn't).
  async function revalidateCurrentBook() {
    const key = WB_KEY;
    staleView = true; // the notice shows only if it takes long (usually only a few cells come)
    const notice = setTimeout(() => { if (staleView && key === WB_KEY) setStale(true); }, 900);
    try { await reloadFromServer(); } catch (e) { /* the copy shown stays */ }
    finally { clearTimeout(notice); if (key === WB_KEY) { setStale(false); editsWhileStale.clear(); } }
  }

  // once the open book is ready, the other books are downloaded quietly and in parallel, so opening
  // them does not have to wait for a full download. They are followed live from then on; one last
  // cheap check makes sure nothing was missed meanwhile.
  // Only when something needs them (loadBook: a dashboard, a simulation): calculating the three books on
  // every visit kept the page busy for seconds. Opening the page just leaves the files of the others in this
  // browser (keepOthersAtHand), so switching to one doesn't wait for the download.
  let keptAtHand = false;
  function preloadOtherBooks() {
    if (keptAtHand) return;
    keptAtHand = true;
    setTimeout(() => whenIdle(async () => {
      for (const key of VALID_WB_KEYS) {
        if (key === WB_KEY || workbookCache.has(key) || workbookLoading.has(key)) continue;
        try {
          const saved = await cachedBook(key);
          if (saved && saved.headers.get('X-Book-Rev') && copyFresh(saved)) continue; // opened with only what changed
          const res = await fetch(bookUrl(key), { cache: 'no-store' });
          if (res.ok) await storeBook(key, res);
        } catch (e) { /* downloaded when opened */ }
      }
    }), 3000);
  }
  // another book in memory, calculated and followed live from then on (null when it can't be loaded)
  async function loadBook(key) {
    if (!VALID_WB_KEYS.includes(key)) return null;
    if (key !== WB_KEY && !workbookCache.has(key)) await followBooks([key]);
    const eng = key === WB_KEY ? engine : workbookEngineCache.get(key);
    while (eng && eng.pending) await new Promise(resolve => setTimeout(resolve, 20));
    return key === WB_KEY ? workbook : workbookCache.get(key) || null;
  }
  function followBooks(keys) {
    const start = async () => {
      await Promise.all(keys.map(async key => {
        try { await prefetchWorkbook(key); } catch (e) { /* opened normally later */ }
      }));
      connectLive(); // now following them too
      // changes between their download and the new connection: a cheap "changed?" (ETag) before
      // trusting them; anything arriving meanwhile also sends them to be checked when opened
      const preloaded = keys.filter(k => k !== WB_KEY && workbookCache.has(k) && !trackedBooks.has(k));
      preloaded.forEach(k => checkingBooks.add(k));
      for (let i = 0; i < 50 && !(liveSource && liveSource.readyState === 1); i++) await new Promise(r => setTimeout(r, 200));
      await Promise.all(preloaded.map(async k => {
        try {
          const rev = bookRevs.get(k);
          const ch = rev ? await fetchChanges(k, rev) : null;
          if (ch && !hasChanges(ch) && !staleBooks.has(k) && k !== WB_KEY) trackedBooks.add(k);
          else staleBooks.add(k); // brought up to date (only what changed) when opened
        } catch (e) { staleBooks.add(k); }
        checkingBooks.delete(k);
      }));
    };
    return start();
  }

  async function reloadFromServer() {
    await flushPendingSave();
    const key = WB_KEY;
    // usually only a few cells changed: only those come
    try { if (await catchUpOpenBook(key)) return; } catch (e) { /* the whole book below */ }
    if (key !== WB_KEY) return;
    const res = await fetch(bookUrl(key), { cache: 'no-store' });
    if (key !== WB_KEY || !res.ok) return;
    const rev = res.headers.get('X-Book-Rev');
    storeBook(key, res.clone());
    const fresh = await res.json();
    if (key !== WB_KEY) return;
    if (!(await replaceWithFresh(fresh, key))) return;
    if (rev) bookRevs.set(key, rev); else bookRevs.delete(key);
  }

  async function init() {
    try {
      await loadFirstWorkbook();
    } catch (err) {
      setStale(false);
      const localBackup = localStorage.getItem(BACKUP_KEY);
      if (localBackup) {
        activateWorkbook(JSON.parse(localBackup), WB_KEY);
      } else {
        const fallback = await fetch(initialWorkbookPath(WB_KEY), { cache: 'force-cache' });
        activateWorkbook(await fallback.json(), WB_KEY);
      }
    }

    sheetCanvasWrapper.style.zoom = `${zoomLevel}%`;
    const zLbl = document.getElementById('zoomLabel');
    if (zLbl) zLbl.textContent = `${zoomLevel}%`;

    bindEvents();
    bindWorkspaceNavigation();
    pollActualizarData();
    pollActualizarInventario();
    if (WB_KEY === 'reunion') pollInventarioViernes();

    // Other apartados are warmed only when the user points to or focuses a
    // tab. Never download/recalculate the other large workbooks during the
    // first paint of the current one.
  }

  // Undo history stores only the sheets an action touches (big workbooks would not fit otherwise)
  const UNDO_BYTES_BUDGET = 120 * 1024 * 1024;
  function captureState(names) {
    const saved = {};
    let bytes = 0;
    for (const n of new Set(names)) {
      const json = workbook.sheets[n] ? JSON.stringify(workbook.sheets[n]) : null;
      saved[n] = json;
      bytes += json ? json.length : 0;
    }
    const pivotsJson = JSON.stringify(workbook.pivots || []);
    return { order: [...(workbook.sheetOrder || [])], keys: Object.keys(workbook.sheets), saved, bytes: bytes + pivotsJson.length, pivots: pivotsJson };
  }

  // Typing in one cell keeps only that cell in the history (copying a big sheet on every edit is slow):
  // cells = { sheet: { coord: JSON of the cell, or null when empty } }
  function captureCells(sheetName, coords) {
    const sheet = workbook.sheets[sheetName];
    const saved = {};
    for (const c of coords) saved[c] = sheet && sheet.cells[c] !== undefined ? JSON.stringify(sheet.cells[c]) : null;
    return { order: [...(workbook.sheetOrder || [])], keys: Object.keys(workbook.sheets), saved: {}, cells: { [sheetName]: saved }, bytes: 200 * coords.length };
  }

  function restoreState(snap) {
    if (snap.cells) {
      for (const [n, saved] of Object.entries(snap.cells)) {
        const sheet = workbook.sheets[n];
        if (!sheet) continue;
        for (const [c, json] of Object.entries(saved)) {
          if (json === null) delete sheet.cells[c];
          else sheet.cells[c] = JSON.parse(json);
        }
        markSheetDirty(n, Object.keys(saved));
      }
      return;
    }
    const keys = new Set(snap.keys);
    for (const n of Object.keys(workbook.sheets)) {
      if (!keys.has(n)) { delete workbook.sheets[n]; markSheetDirty(n); }
    }
    for (const [n, json] of Object.entries(snap.saved)) {
      const before = workbook.sheets[n];
      if (json === null) delete workbook.sheets[n];
      else {
        workbook.sheets[n] = JSON.parse(json);
        if (before && sentSheets.has(before)) sentSheets.set(workbook.sheets[n], sentSheets.get(before));
      }
      markSheetDirty(n);
    }
    workbook.sheetOrder = [...snap.order];
    if (snap.pivots !== undefined) workbook.pivots = JSON.parse(snap.pivots);
  }

  function trimHistory(stack) {
    let total = stack.reduce((sum, s) => sum + s.bytes, 0);
    while (stack.length > MAX_HISTORY || (stack.length > 1 && total > UNDO_BYTES_BUDGET)) total -= stack.shift().bytes;
  }

  function pushUndoCells(sheetName, coords) {
    undoStack.push(captureCells(sheetName, coords));
    trimHistory(undoStack);
    redoStack.length = 0;
    updateUndoRedoButtons();
  }

  function pushUndoState(sheetNames = [activeSheet]) {
    const snap = captureState(sheetNames);
    const last = undoStack[undoStack.length - 1];
    const sameSaved = (a, b) => {
      const ka = Object.keys(a), kb = Object.keys(b);
      return ka.length === kb.length && ka.every(k => k in b && a[k] === b[k]);
    };
    if (last && !last.cells && snap.bytes < 2e6 && sameSaved(last.saved, snap.saved) && last.order.join('|') === snap.order.join('|')) return;
    undoStack.push(snap);
    trimHistory(undoStack);
    redoStack.length = 0;
    updateUndoRedoButtons();
  }

  function mirrorOf(snap) {
    if (snap.cells) {
      const [n, saved] = Object.entries(snap.cells)[0];
      return captureCells(n, Object.keys(saved));
    }
    const current = new Set(Object.keys(workbook.sheets));
    const names = new Set(Object.keys(snap.saved));
    for (const n of current) if (!snap.keys.includes(n)) names.add(n);
    return captureState([...names]);
  }

  function updateUndoRedoButtons() {
    document.getElementById('btnUndo').disabled = undoStack.length === 0;
    document.getElementById('btnRedo').disabled = redoStack.length === 0;
  }

  // ---- REUNION BLOQUEADA: sheet "Reunion" fills itself (Cor from Plan de cosecha, new flowers, PegarData...),
  //   so people can look (move, select, copy, filters, +/-, hide flowers in 0, Cor marks) but not change it:
  //   no typing, paste, delete, cut, fill, format, rows, sort, rename / delete / move the tab.
  //   "Ocultar ▾ -> Desbloquear página" unlocks it on this page only, until it is locked again or the page reloads.
  //   The server's own updates are not affected (they don't go through these user actions).
  // Probando (Requerimiento Vs Proyeccion) is always locked the same way: its numbers come from the data; only its
  // Min is typed, by double click (pivot.js, saved in Productos), and its filters / + - still work
  const isProbandoLocked = name => WB_KEY === 'rvp' && name === 'Probando';
  function isLockedSheet(name) { return (WB_KEY === 'reunion' && name === LOCKED_SHEET && !lockedSheetOpen) || isProbandoLocked(name); }
  // true (and a notice) when the action would change the locked sheet; quiet: no notice (previews)
  function lockedEdit(names = [activeSheet], quiet = false) {
    if (!names.some(isLockedSheet)) return false;
    if (!quiet && Date.now() - lockToastAt > 1500) {
      lockToastAt = Date.now();
      showToast(names.some(isProbandoLocked) ? 'Probando se calcula solo y no se edita. El Min: doble clic en su celda'
        : 'Reunion se llena sola desde Plan de cosecha. Para editar: Ocultar → Desbloquear página', true);
    }
    return true;
  }
  // ---- TOTAL PRO (Plan de cosecha, sheets "P Cosecha ..."): the column titled TOTAL PRO in row 4 is
  //   =SUM of the days captured with + of the first week; nobody types, pastes, deletes, fills or cuts over it
  //   (rows 5 and below; formats can still change).
  function totalProCols(sheetName) {
    if (WB_KEY !== 'cosecha' || !/^P\s*Cosecha/i.test(String(sheetName || '').trim())) return null;
    const sh = workbook && workbook.sheets[sheetName];
    if (!sh || !sh.cells) return null;
    const cols = [];
    const last = Math.max(sh.maxCol || 0, 60);
    for (let c = 1; c <= last; c++) {
      const cell = sh.cells[`${indexToCol(c)}4`];
      if (cell && /^TOTAL\s*PRO$/i.test(String(cell.v ?? '').trim())) cols.push(c);
    }
    return cols.length ? cols : null;
  }
  // same, remembered per sheet while drawing (checked again only if row 4 of that column changed)
  const totalProCache = new WeakMap();
  function totalProColsFast(sheetName, sh) {
    if (WB_KEY !== 'cosecha' || !sh) return [];
    const hit = totalProCache.get(sh);
    if (hit && hit.name === sheetName && hit.cols.every(c => /^TOTAL\s*PRO$/i.test(String((sh.cells[`${indexToCol(c)}4`] || {}).v ?? '').trim()))) return hit.cols;
    const cols = totalProCols(sheetName) || [];
    totalProCache.set(sh, { name: sheetName, cols });
    return cols;
  }
  const spanOf = (a, b) => Array.from({ length: Math.max(0, b - a + 1) }, (_, i) => a + i);
  // true (and a notice) when the target rows x cols touch TOTAL PRO
  function totalProHit(sheetName, rows, cols, quiet = false) {
    const tp = totalProCols(sheetName);
    if (!tp || !tp.some(c => cols.includes(c)) || !rows.some(r => r >= 5)) return false;
    if (!quiet && Date.now() - lockToastAt > 1500) {
      lockToastAt = Date.now();
      showToast('TOTAL PRO se calcula solo: suma de los días capturados con +. No se puede escribir ahí', true);
    }
    return true;
  }
  function totalProHitBounds(b, quiet = false) { return totalProHit(activeSheet, spanOf(b.minRow, b.maxRow), spanOf(b.minCol, b.maxCol), quiet); }
  function snapSheets(snap) { return Object.keys((snap && (snap.cells || snap.saved)) || {}); }
  function updateUnlockButton() {
    const btn = document.getElementById('btnUnlockSheet');
    if (!btn) return;
    const applies = WB_KEY === 'reunion' && activeSheet === LOCKED_SHEET;
    btn.style.display = applies ? '' : 'none';
    btn.classList.toggle('checked', lockedSheetOpen);
    btn.querySelector('.chk').textContent = lockedSheetOpen ? '✓' : '';
    document.body.classList.toggle('sheet-unlocked', applies && lockedSheetOpen);
  }
  function setLockedSheetOpen(open) {
    if (inlineEditor) closeInlineEditor(false);
    lockedSheetOpen = open;
    updateUnlockButton();
    showToast(open ? '🔓 Reunion desbloqueada en esta página (se vuelve a bloquear al recargar)' : '🔒 Reunion bloqueada');
  }

  function undo() {
    if (waitWhileUpdating()) return;
    if (undoStack.length === 0) return;
    if (lockedEdit(snapSheets(undoStack[undoStack.length - 1]))) return;
    const prev = undoStack.pop();
    redoStack.push(mirrorOf(prev));
    trimHistory(redoStack);
    restoreState(prev);
    updateUndoRedoButtons();
    if (prev.cells) {
      const changes = Object.entries(prev.cells).flatMap(([n, saved]) => Object.keys(saved).map(c => [n, c]));
      refreshValues(engine.recalculateCells(changes));
      selectCell(selectedCoord, false);
      clearTimeout(saveTimeout);
      saveTimeout = setTimeout(queueWorkbookSave, 300);
      showToast('Action undone (Ctrl+Z)');
      return;
    }
    if (!workbook.sheets[activeSheet] || workbook.sheets[activeSheet].hidden) activeSheet = visibleSheets()[0];
    engine = new window.FormulaEngine(workbook);
    recalcSoon();
    renderSheetTabs();
    renderSheet();
    selectCell(selectedCoord, false);
    saveWorkbookState();
    showToast('Action undone (Ctrl+Z)');
  }

  function redo() {
    if (waitWhileUpdating()) return;
    if (redoStack.length === 0) return;
    if (lockedEdit(snapSheets(redoStack[redoStack.length - 1]))) return;
    const next = redoStack.pop();
    undoStack.push(mirrorOf(next));
    trimHistory(undoStack);
    restoreState(next);
    updateUndoRedoButtons();
    if (next.cells) {
      const changes = Object.entries(next.cells).flatMap(([n, saved]) => Object.keys(saved).map(c => [n, c]));
      refreshValues(engine.recalculateCells(changes));
      selectCell(selectedCoord, false);
      clearTimeout(saveTimeout);
      saveTimeout = setTimeout(queueWorkbookSave, 300);
      showToast('Action redone (Ctrl+Y)');
      return;
    }
    if (!workbook.sheets[activeSheet] || workbook.sheets[activeSheet].hidden) activeSheet = visibleSheets()[0];
    engine = new window.FormulaEngine(workbook);
    recalcSoon();
    renderSheetTabs();
    renderSheet();
    selectCell(selectedCoord, false);
    saveWorkbookState();
    showToast('Action redone (Ctrl+Y)');
  }

  // Saving sends only the sheets that changed (PATCH), and of each one only the cells that changed
  // (sheetDelta.js): the first save of a sheet sends it whole, later ones send deltas against it.
  const dirtySheets = new Set();
  const touchedCells = new Map();     // sheet -> Set of the only cells that changed (absent: compare the whole sheet)
  const sentSheets = new WeakMap();   // sheet object -> { name, snap }: what the server has, as last sent
  function markSheetDirty(name, coords) {
    if (!name) return;
    if (!coords) touchedCells.delete(name);
    else if (!dirtySheets.has(name)) touchedCells.set(name, new Set(coords));
    else if (touchedCells.has(name)) coords.forEach(c => touchedCells.get(name).add(c));
    dirtySheets.add(name);
  }
  function forgetSent(names, wb) {
    for (const n of names) if (wb.sheets[n]) sentSheets.delete(wb.sheets[n]);
  }
  // remembers a sheet as the server has it, a few thousand cells at a time so the page stays responsive;
  // until it is complete the snapshot is "partial" (touched cells can still be sent as a delta)
  const LEARN_CHUNK = 3000;
  function learnSent(sheet, name) {
    const snap = { known: new Map(), knownProps: window.SheetDelta.propsOf(sharedView(sheet)), partial: true };
    const entry = { name, snap };
    sentSheets.set(sheet, entry);
    const coords = Object.keys(sheet.cells || {});
    let i = 0;
    const step = () => {
      if (sentSheets.get(sheet) !== entry) return; // relearned meanwhile
      const cells = sheet.cells || {};
      for (const end = Math.min(coords.length, i + LEARN_CHUNK); i < end; i++) {
        const cell = cells[coords[i]];
        if (cell !== undefined && !snap.known.has(coords[i])) snap.known.set(coords[i], JSON.stringify(cell));
      }
      if (i < coords.length) setTimeout(step, 0);
      else snap.partial = false;
    };
    setTimeout(step, 0);
    return entry;
  }

  let saveTimeout = null;
  let saving = Promise.resolve();
  function queueWorkbookSave() {
    if (engine && engine.pending) { saveTimeout = setTimeout(queueWorkbookSave, 100); return; } // the final values are saved
    saveTimeout = null;
    // simulación en esta PC (sim.js): nada se guarda; lo capturado mientras tanto también es simulado
    if (window.MauriSim && window.MauriSim.active()) { dirtySheets.clear(); touchedCells.clear(); return; }
    const names = [...dirtySheets];
    if (!names.length || !workbook) return;
    const touched = new Map(touchedCells);
    const later = [];
    dirtySheets.clear();
    touchedCells.clear();
    const savedWorkbook = workbook;
    const savedWbKey = WB_KEY;
    // a copy not confirmed with the server yet sends only its cells: its tab order / pivots may be old
    const payload = {
      meta: staleView ? { workbookName: savedWorkbook.workbookName } : {
        workbookName: savedWorkbook.workbookName,
        sheetOrder: savedWorkbook.sheetOrder,
        tables: savedWorkbook.tables || {},
        pivots: savedWorkbook.pivots || [],
        activeSheet
      },
      sheets: {},
      deltas: {},
      deleted: []
    };
    for (const n of names) {
      const sheet = savedWorkbook.sheets[n];
      if (!sheet) { payload.deleted.push(n); continue; }
      const sent = sentSheets.get(sheet);
      const coords = touched.get(n) || null;
      // sent whole only when the server knows it by another name or not at all
      if (!sent || sent.name !== n) {
        payload.sheets[n] = sharedView(sheet);
        learnSent(sheet, n);
        continue;
      }
      // a whole-sheet change while this page is still learning the sheet: wait a moment
      if (!coords && sent.snap.partial) { later.push(n); continue; }
      const diff = window.SheetDelta.diffSheet(sent.snap, sharedView(sheet), coords);
      if (diff) payload.deltas[n] = diff.delta;
    }
    if (later.length) {
      later.forEach(n => markSheetDirty(n));
      clearTimeout(saveTimeout);
      saveTimeout = setTimeout(queueWorkbookSave, 500);
    }
    if (!Object.keys(payload.sheets).length && !Object.keys(payload.deltas).length && !payload.deleted.length && later.length === names.length) return;
    saving = saving.then(async () => {
      try {
        const res = await fetch(`/api/workbook?wb=${savedWbKey}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json', 'X-Client-Id': CLIENT_ID },
          body: JSON.stringify(payload)
        });
        if (res.status === 409) {
          // the server doesn't have some sheet the deltas were for: send them whole
          const { missing = [], wrongBook } = await res.json().catch(() => ({}));
          if (wrongBook) {
            showToast('Este libro se mezcló con otro en esta página; se recarga para no guardar nada equivocado', true);
            setTimeout(() => location.reload(), 2000);
            return;
          }
          forgetSent(missing, savedWorkbook);
          missing.forEach(n => markSheetDirty(n));
          if (missing.length) saveWorkbookState();
          return;
        }
        if (!res.ok) throw new Error(String(res.status));
      } catch (e) {
        forgetSent(names, savedWorkbook); // what was sent is unknown: next save sends those sheets whole
        names.forEach(n => markSheetDirty(n));
        showToast('No se pudo guardar; se reintentará con el próximo cambio', true);
      }
    });
  }

  function saveWorkbookState(coords) {
    markSheetDirty(activeSheet, coords);
    clearTimeout(saveTimeout);
    saveTimeout = setTimeout(queueWorkbookSave, 300);
  }

  async function flushPendingSave() {
    clearTimeout(saveTimeout);
    if (saveTimeout !== null) { settleNow(); queueWorkbookSave(); }
    await saving;
  }

  // ---- last result of the POSCO buttons, always visible next to each one (the toast alone went by too fast)
  const UPDATE_RUNNING_LABEL = {
    btnActualizarData: 'Actualizando Data…',
    btnActualizarInventario: 'Actualizando Inventario…',
    btnActualizarInventarioViernes: 'Actualizando Inventario Viernes…'
  };
  const updateStartedAt = {};
  let updateTicker = null;
  function updateWhen(iso) {
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return '';
    const hora = d.toLocaleTimeString('es-MX', { hour: 'numeric', minute: '2-digit', hour12: true });
    const day = x => new Date(x.getFullYear(), x.getMonth(), x.getDate()).getTime();
    const diff = Math.round((day(new Date()) - day(d)) / 86400000);
    if (diff === 0) return `hoy ${hora}`;
    if (diff === 1) return `ayer ${hora}`;
    return `${d.toLocaleDateString('es-MX', { day: 'numeric', month: 'short' })} ${hora}`;
  }
  function tickRunningButtons() {
    let any = false;
    for (const [id, started] of Object.entries(updateStartedAt)) {
      const button = document.getElementById(id);
      if (!button || !started) continue;
      any = true;
      const secs = Math.max(0, Math.floor((Date.now() - started) / 1000));
      button.textContent = `${UPDATE_RUNNING_LABEL[id]} ${Math.floor(secs / 60)}:${String(secs % 60).padStart(2, '0')}`;
    }
    if (!any) { clearInterval(updateTicker); updateTicker = null; }
  }
  // state: what the server says ({ status, startedAt, finishedAt, rows, error, lastSuccessAt, lastSuccessRows })
  function showLastUpdate(buttonId, state, unit) {
    const button = document.getElementById(buttonId);
    if (!button || !state) return;
    if (state.status === 'running') {
      const started = Date.parse(state.startedAt || '') || updateStartedAt[buttonId] || Date.now();
      updateStartedAt[buttonId] = Math.min(started, Date.now());
      tickRunningButtons();
      if (!updateTicker) updateTicker = setInterval(tickRunningButtons, 1000);
      return;
    }
    delete updateStartedAt[buttonId];
    if (!state.finishedAt) return; // a local hiccup ({status:'idle'}): keep what is shown
    let label = document.getElementById(`${buttonId}Last`);
    if (!label) {
      label = document.createElement('span');
      label.id = `${buttonId}Last`;
      label.className = 'update-last no-print';
      button.insertAdjacentElement('afterend', label);
    }
    label.hidden = WB_KEY !== 'reunion';
    const rows = n => (Number.isFinite(Number(n)) ? `${Number(n).toLocaleString('es-MX')} ${unit}` : '');
    if (state.status === 'failed') {
      label.classList.add('update-failed');
      label.textContent = `Falló ${updateWhen(state.finishedAt)}`;
      const good = state.lastSuccessAt ? `\nÚltima buena: ${updateWhen(state.lastSuccessAt)}${state.lastSuccessRows != null ? ` · ${rows(state.lastSuccessRows)}` : ''}` : '';
      label.title = `Motivo: ${state.error || 'error desconocido'}${good}`;
    } else {
      label.classList.remove('update-failed');
      label.textContent = `Última: ${updateWhen(state.finishedAt)}`;
      label.title = `Última actualización: ${updateWhen(state.finishedAt)}${state.rows != null ? ` · ${rows(state.rows)}` : ''}`;
    }
  }
  // someone else may run them from another computer: ask now and then so everyone sees the last result
  setInterval(() => {
    if (WB_KEY !== 'reunion' || document.hidden) return;
    // a running one already asks every 2 s on its own
    if (!updateStartedAt.btnActualizarData) pollActualizarData();
    if (!updateStartedAt.btnActualizarInventario) pollActualizarInventario();
    if (!updateStartedAt.btnActualizarInventarioViernes) pollInventarioViernes();
  }, 60000);

  function setActualizarDataButtonState(state) {
    const button = document.getElementById('btnActualizarData');
    if (!button) return;
    const running = state && state.status === 'running';
    button.disabled = running;
    button.classList.toggle('is-running', running);
    button.setAttribute('aria-busy', running ? 'true' : 'false');
    button.textContent = running ? 'Actualizando Data…' : 'Actualizar Data';
    showLastUpdate('btnActualizarData', state, 'filas');
  }

  // the new data already arrived live (only the sheets that changed); this asks only for anything missing
  async function showUpdatedSheet(name) {
    await reloadFromServer();
    if (workbook.sheets[name] && !workbook.sheets[name].hidden && activeSheet !== name) switchSheet(name);
  }
  function reloadWorkbookAfterActualizarData() { return showUpdatedSheet('PegarData'); }

  async function pollActualizarData() {
    if (WB_KEY !== 'reunion' || actualizarDataPollInFlight) return;
    clearTimeout(actualizarDataPollTimer);
    actualizarDataPollTimer = null;
    actualizarDataPollInFlight = true;
    try {
      const response = await fetch('/api/actualizar-data?wb=reunion', { cache: 'no-store' });
      const state = await response.json().catch(() => ({}));
      if (!response.ok) throw new Error(state.error || `Error ${response.status}`);
      setActualizarDataButtonState(state);

      if (state.status === 'running') {
        actualizarDataPollTimer = setTimeout(pollActualizarData, 2000);
        return;
      }

      const noticeId = state.finishedAt || '';
      const lastNotice = localStorage.getItem(actualizarDataNoticeKey) || '';
      if (noticeId && noticeId !== lastNotice && state.status === 'succeeded') {
        await reloadWorkbookAfterActualizarData();
        localStorage.setItem(actualizarDataNoticeKey, noticeId);
        showToast(`PegarData actualizada: ${state.rows} filas.`, false, { ms: 12000 });
      } else if (noticeId && noticeId !== lastNotice && state.status === 'failed') {
        localStorage.setItem(actualizarDataNoticeKey, noticeId);
        showToast(`Actualizar Data falló: ${state.error || 'error desconocido'}`, true, { sticky: true });
      }
    } catch (error) {
      setActualizarDataButtonState({ status: 'idle' });
      showToast(`No se pudo consultar Actualizar Data: ${error.message}`, true);
    } finally {
      actualizarDataPollInFlight = false;
    }
  }

  async function actualizarDataDesdePosco() {
    const button = document.getElementById('btnActualizarData');
    if (!button || button.disabled) return;
    setActualizarDataButtonState({ status: 'running' });
    showToast('Descargando POSCO y actualizando PegarData…');
    try {
      // Conserva antes cualquier edición local pendiente de guardar.
      saveWorkbookState();
      await new Promise(resolve => setTimeout(resolve, 500));
      await saving;

      const response = await fetch('/api/actualizar-data?wb=reunion', { method: 'POST' });
      const state = await response.json().catch(() => ({}));
      if (!response.ok && response.status !== 202) throw new Error(state.error || `Error ${response.status}`);
      await pollActualizarData();
    } catch (error) {
      setActualizarDataButtonState({ status: 'idle' });
      showToast(`Actualizar Data falló: ${error.message}`, true, { sticky: true });
    }
  }

  function setActualizarInventarioButtonState(state) {
    const button = document.getElementById('btnActualizarInventario');
    if (!button) return;
    const running = state && state.status === 'running';
    button.disabled = running;
    button.classList.toggle('is-running', running);
    button.setAttribute('aria-busy', running ? 'true' : 'false');
    button.textContent = running ? 'Actualizando Inventario…' : 'Actualizar Inventario';
    showLastUpdate('btnActualizarInventario', state, 'filas');
  }

  function reloadWorkbookAfterActualizarInventario() { return showUpdatedSheet('Inventario'); }

  async function pollActualizarInventario() {
    if (WB_KEY !== 'reunion' || actualizarInventarioPollInFlight) return;
    clearTimeout(actualizarInventarioPollTimer);
    actualizarInventarioPollTimer = null;
    actualizarInventarioPollInFlight = true;
    try {
      const response = await fetch('/api/actualizar-inventario?wb=reunion', { cache: 'no-store' });
      const state = await response.json().catch(() => ({}));
      if (!response.ok) throw new Error(state.error || `Error ${response.status}`);
      setActualizarInventarioButtonState(state);

      if (state.status === 'running') {
        actualizarInventarioPollTimer = setTimeout(pollActualizarInventario, 2000);
        return;
      }

      const noticeId = state.finishedAt || '';
      const lastNotice = localStorage.getItem(actualizarInventarioNoticeKey) || '';
      if (noticeId && noticeId !== lastNotice && state.status === 'succeeded') {
        await reloadWorkbookAfterActualizarInventario();
        localStorage.setItem(actualizarInventarioNoticeKey, noticeId);
        showToast(`Inventario actualizado: ${state.rows} filas.`, false, { ms: 12000 });
      } else if (noticeId && noticeId !== lastNotice && state.status === 'failed') {
        localStorage.setItem(actualizarInventarioNoticeKey, noticeId);
        showToast(`Actualizar Inventario falló: ${state.error || 'error desconocido'}`, true, { sticky: true });
      }
    } catch (error) {
      setActualizarInventarioButtonState({ status: 'idle' });
      showToast(`No se pudo consultar Actualizar Inventario: ${error.message}`, true);
    } finally {
      actualizarInventarioPollInFlight = false;
    }
  }

  // Actualizar Inventario / Inventario Viernes ask for the password kept in the server's .env (one for both)
  // so they are not run by mistake; while none is set there, they only ask to confirm.
  // Returns the password ('' when none is needed) or null when cancelled.
  async function askInventarioPassword(label, stateUrl) {
    let required = true; // if the server can't be asked, the password is asked anyway
    try {
      const r = await fetch(stateUrl, { cache: 'no-store' });
      const st = await r.json().catch(() => ({}));
      if (r.ok && st.passwordRequired === false) required = false;
    } catch (e) { /* asked anyway */ }
    if (!required) return confirm(`¿Seguro que quieres ejecutar "${label}"?`) ? '' : null;
    return new Promise(resolve => {
      const back = document.createElement('div');
      back.className = 'no-print';
      back.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,.35);z-index:100000;display:flex;align-items:center;justify-content:center;';
      back.innerHTML = `<form style="background:#fff;border-radius:8px;padding:18px 20px;min-width:300px;box-shadow:0 10px 30px rgba(0,0,0,.25);font:14px Segoe UI,Arial,sans-serif;color:#222">
        <div style="font-weight:700;margin-bottom:6px">${escapeHtml(label)}</div>
        <div style="margin-bottom:10px;color:#555">Escribe la contraseña para ejecutarlo.</div>
        <input type="password" autocomplete="off" style="width:100%;box-sizing:border-box;padding:7px 8px;border:1px solid #bbb;border-radius:4px;font-size:14px">
        <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:14px">
          <button type="button" data-cancel style="padding:6px 14px;border:1px solid #bbb;background:#f4f4f4;border-radius:4px;cursor:pointer">Cancelar</button>
          <button type="submit" style="padding:6px 14px;border:0;background:#074c73;color:#fff;border-radius:4px;cursor:pointer">Ejecutar</button>
        </div></form>`;
      const form = back.querySelector('form');
      const input = back.querySelector('input');
      const done = value => { back.remove(); resolve(value); };
      form.addEventListener('submit', e => { e.preventDefault(); done(input.value); });
      back.querySelector('[data-cancel]').addEventListener('click', () => done(null));
      back.addEventListener('mousedown', e => { if (e.target === back) done(null); });
      input.addEventListener('keydown', e => { e.stopPropagation(); if (e.key === 'Escape') done(null); });
      document.body.appendChild(back);
      input.focus();
    });
  }

  async function actualizarInventarioDesdePosco() {
    const button = document.getElementById('btnActualizarInventario');
    if (!button || button.disabled) return;
    const password = await askInventarioPassword('Actualizar Inventario', '/api/actualizar-inventario?wb=reunion');
    if (password === null || button.disabled) return;
    setActualizarInventarioButtonState({ status: 'running' });
    showToast('Descargando POSCO y actualizando Inventario…');
    try {
      saveWorkbookState();
      await new Promise(resolve => setTimeout(resolve, 500));
      await saving;

      const response = await fetch('/api/actualizar-inventario?wb=reunion', { method: 'POST', headers: { 'X-Inventario-Password': encodeURIComponent(password) } });
      const state = await response.json().catch(() => ({}));
      if (response.status === 401) { setActualizarInventarioButtonState({ status: 'idle' }); showToast('Contraseña incorrecta: no se actualizó el Inventario.', true); return; }
      if (!response.ok && response.status !== 202) throw new Error(state.error || `Error ${response.status}`);
      await pollActualizarInventario();
    } catch (error) {
      setActualizarInventarioButtonState({ status: 'idle' });
      showToast(`Actualizar Inventario falló: ${error.message}`, true, { sticky: true });
    }
  }

  // "Actualizar Inventario Viernes": the same POSCO report as Actualizar Inventario, kept in the hidden
  // sheet "Inventario Viernes" (server.js); it only reaches the Append of Requerimiento Vs Proyeccion
  let inventarioViernesPollTimer = null;
  const inventarioViernesNoticeKey = 'reunion123_inventario_viernes_notice';
  function setInventarioViernesButtonState(state) {
    const button = document.getElementById('btnActualizarInventarioViernes');
    if (!button) return;
    const running = state && state.status === 'running';
    button.disabled = running;
    button.classList.toggle('is-running', running);
    button.textContent = running ? 'Actualizando Inventario Viernes…' : 'Actualizar Inventario Viernes';
    showLastUpdate('btnActualizarInventarioViernes', state, 'filas');
  }
  async function pollInventarioViernes() {
    clearTimeout(inventarioViernesPollTimer);
    try {
      const response = await fetch('/api/actualizar-inventario-viernes?wb=reunion', { cache: 'no-store' });
      const state = await response.json().catch(() => ({}));
      if (!response.ok) throw new Error(state.error || `Error ${response.status}`);
      setInventarioViernesButtonState(state);
      if (state.status === 'running') { inventarioViernesPollTimer = setTimeout(pollInventarioViernes, 2000); return; }
      const noticeId = state.finishedAt || '';
      if (!noticeId || noticeId === (localStorage.getItem(inventarioViernesNoticeKey) || '')) return;
      localStorage.setItem(inventarioViernesNoticeKey, noticeId);
      if (state.status === 'succeeded') showToast(`Inventario Viernes actualizado: ${state.rows} filas (va al Append de Requerimiento Vs Proyeccion).`, false, { ms: 12000 });
      else if (state.status === 'failed') showToast(`Actualizar Inventario Viernes falló: ${state.error || 'error desconocido'}`, true, { sticky: true });
    } catch (error) {
      setInventarioViernesButtonState({ status: 'idle' });
      showToast(`No se pudo consultar Actualizar Inventario Viernes: ${error.message}`, true);
    }
  }
  async function actualizarInventarioViernes() {
    const button = document.getElementById('btnActualizarInventarioViernes');
    if (!button || button.disabled) return;
    const password = await askInventarioPassword('Actualizar Inventario Viernes', '/api/actualizar-inventario-viernes?wb=reunion');
    if (password === null || button.disabled) return;
    setInventarioViernesButtonState({ status: 'running' });
    showToast('Descargando el inventario de POSCO (Inventario Viernes)…');
    try {
      await flushPendingSave();
      const response = await fetch('/api/actualizar-inventario-viernes?wb=reunion', { method: 'POST', headers: { 'X-Inventario-Password': encodeURIComponent(password) } });
      const state = await response.json().catch(() => ({}));
      if (response.status === 401) { setInventarioViernesButtonState({ status: 'idle' }); showToast('Contraseña incorrecta: no se actualizó Inventario Viernes.', true); return; }
      if (!response.ok && response.status !== 202) throw new Error(state.error || `Error ${response.status}`);
      await pollInventarioViernes();
    } catch (error) {
      setInventarioViernesButtonState({ status: 'idle' });
      showToast(`Actualizar Inventario Viernes falló: ${error.message}`, true, { sticky: true });
    }
  }

  const FONT_FAMILY_WHITELIST = new Set(['Aptos Narrow', 'Aptos', 'Calibri', 'Arial', 'Georgia', 'Times New Roman', 'Courier New', 'Verdana']);

  function formatCellDisplay(rawVal, s) {
    const numFmt = s && s.numFmt;
    if (!numFmt || numFmt === 'general' || typeof rawVal !== 'number' || Number.isNaN(rawVal)) return rawVal;
    const decimals = s && typeof s.decimals === 'number' ? s.decimals : 2;
    const fixed = rawVal.toLocaleString('en-US', { minimumFractionDigits: decimals, maximumFractionDigits: decimals });
    if (numFmt === 'currency') return `$${fixed}`;
    if (numFmt === 'percent') return `${fixed}%`;
    return fixed; // 'number'
  }

  // With border-collapse, the left/top neighbor's border wins ties, so a
  // border is drawn on both cells sharing the edge.
  // Style of a cell: its own, else the sheet default (only inside the area it covered in Excel)
  function styleAt(sheet, row, col) {
    const cell = sheet.cells[`${indexToCol(col)}${row}`];
    if (cell && cell.s) return cell.s;
    const d = sheet.defaultStyle;
    if (!d) return null;
    const b = sheet.styleBounds;
    if (b && (row > b.rows || col > b.cols)) return null;
    return d;
  }

  function getEffectiveBorder(sheet, col, row, rowSpan = 1, colSpan = 1) {
    const b = (c, r) => {
      const st = styleAt(sheet, r, c);
      return (st && st.border) || {};
    };
    const r2 = row + rowSpan - 1;
    const c2 = col + colSpan - 1;
    const out = { top: false, bottom: false, left: false, right: false };
    // a merged block takes each edge from the cells along that edge (and their neighbours)
    for (let c = col; c <= c2; c++) {
      if (b(c, row).top || (row > 1 && b(c, row - 1).bottom)) out.top = true;
      if (b(c, r2).bottom || b(c, r2 + 1).top) out.bottom = true;
    }
    for (let r = row; r <= r2; r++) {
      if (b(col, r).left || (col > 1 && b(col - 1, r).right)) out.left = true;
      if (b(c2, r).right || b(c2 + 1, r).left) out.right = true;
    }
    return out;
  }

  // a cell without its own style uses the sheet default; editing its format starts from that
  function baseStyle(sheet) {
    return sheet && sheet.defaultStyle ? JSON.parse(JSON.stringify(sheet.defaultStyle)) : {};
  }

  function buildCellStyleAttr(s, border) {
    if (!s) s = {};
    const parts = [];
    if (s.bg) parts.push(`background-color:${s.bg}`);
    if (s.color) parts.push(`color:${s.color}`);
    if (s.fontFamily && FONT_FAMILY_WHITELIST.has(s.fontFamily)) parts.push(`font-family:'${s.fontFamily}',${s.fontFamily === 'Aptos Narrow' ? "'Arial Narrow'," : ''}sans-serif`);
    if (s.fontSize) parts.push(`font-size:${Math.max(6, Math.min(72, Number(s.fontSize) || 11))}pt`);
    if (s.bold) parts.push('font-weight:700');
    if (s.italic) parts.push('font-style:italic');
    const decorations = [];
    if (s.underline) decorations.push('underline');
    if (s.strike) decorations.push('line-through');
    if (decorations.length) parts.push(`text-decoration:${decorations.join(' ')}`);
    if (s.align) parts.push(`text-align:${s.align}`);
    if (s.valign) parts.push(`vertical-align:${s.valign}`);
    if (s.wrap) parts.push('white-space:normal', 'word-break:break-word', 'height:auto');
    if (s.indent) parts.push(`padding-left:${4 + Math.min(15, Number(s.indent) || 0) * 12}px`);
    if (border) {
      if (border.top) parts.push(border.top === 'thick' ? 'border-top:3px solid #1f4e78' : 'border-top:1px solid #1e293b');
      if (border.right) parts.push(border.right === 'thick' ? 'border-right:3px solid #1f4e78' : 'border-right:1px solid #1e293b');
      if (border.bottom) parts.push(border.bottom === 'thick' ? 'border-bottom:3px solid #1f4e78' : 'border-bottom:1px solid #1e293b');
      // 'thick': the strong separator between day blocks of the Reunion view (pivot.js)
      if (border.left) parts.push(border.left === 'thick' ? 'border-left:3px solid #1f4e78' : 'border-left:1px solid #1e293b');
    }
    return parts.length ? ` style="${parts.join(';')}"` : '';
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function getLastRealRow(sheetName) {
    const sheet = workbook.sheets[sheetName];
    if (!sheet || !sheet.cells) return 1;
    let lastRow = 1;
    const cells = sheet.cells;
    // runs on every render of big sheets: read the row number straight from the key's digits
    for (const coord in cells) {
      const cell = cells[coord];
      if (!cell || cell.v === '' || cell.v === null || cell.v === undefined) continue;
      let i = coord.length;
      while (i > 0 && coord.charCodeAt(i - 1) >= 48 && coord.charCodeAt(i - 1) <= 57) i--;
      const row = Number(coord.slice(i));
      if (row > lastRow) lastRow = row;
    }
    return lastRow;
  }

  function buildMergeMap(sheet) {
    const skipCells = new Set();
    const spanMap = {};
    const merges = sheet.merges || [];

    for (const rng of merges) {
      const parts = rng.split(':');
      if (parts.length !== 2) continue;
      const start = parseCoord(parts[0]);
      const end = parseCoord(parts[1]);
      if (!start || !end) continue;
      const colspan = end.col - start.col + 1;
      const rowspan = end.row - start.row + 1;
      spanMap[start.coord] = { colspan, rowspan };
      for (let r = start.row; r <= end.row; r++) {
        for (let c = start.col; c <= end.col; c++) {
          const coord = `${indexToCol(c)}${r}`;
          if (coord !== start.coord) skipCells.add(coord);
        }
      }
    }
    return { skipCells, spanMap };
  }

  // Render Sheet Tabs
  function visibleSheets() {
    return (workbook.sheetOrder || Object.keys(workbook.sheets)).filter(n => workbook.sheets[n] && !workbook.sheets[n].hidden);
  }

  // tab color by kind of sheet (by name, so new weeks get theirs): datos = filled by the system, trabajo = where
  // they work, reporte = pivots / reports, prueba = tests. Other names keep the plain tab.
  function tabGroup(name) {
    const n = String(name).trim();
    if (WB_KEY === 'reunion') {
      if (n === 'Reunion') return 'trabajo';
      if (n === 'Inventario' || n === 'PegarData') return 'datos';
    } else if (WB_KEY === 'cosecha') {
      if (/^P Cosecha/i.test(n)) return 'trabajo';
      if (/^TD/i.test(n)) return 'reporte';
    } else if (WB_KEY === 'rvp') {
      if (n === 'Append') return 'datos';
      if (n === 'Proyeccion-Requerimiento' || n === 'compra de flor') return 'trabajo';
      if (/^Weeks x FechaProduccion/i.test(n) || n === 'Table Galleria') return 'reporte';
      if (n === 'Probando') return 'prueba';
    }
    return '';
  }

  function renderSheetTabs() {
    // "↺ Restablecer vista" (top bar) only on Probando and Weeks x FechaProduccion Orders (pivot.js resetView)
    const resetBtn = document.getElementById('btnResetPivot');
    if (resetBtn) resetBtn.hidden = !(WB_KEY === 'rvp' && (activeSheet === 'Probando' || activeSheet === 'Weeks x FechaProduccion Orders'));
    const order = visibleSheets();
    const canDelete = order.length > 1;
    sheetTabsList.innerHTML = order
      .map(
        name => `<div class="sheet-tab${name === activeSheet ? ' active' : ''}${tabGroup(name) ? ` tab-${tabGroup(name)}` : ''}" data-sheet="${escapeHtml(name)}" draggable="true" title="Click to open • Double-click to rename • Right-click for options • Drag to move">
          ${workbook.sheets[name].tabColor ? `<span class="tab-color-dot" style="background:${escapeHtml(workbook.sheets[name].tabColor)}"></span>` : ''}
          <span class="sheet-tab-label">${escapeHtml(name)}</span>
          ${canDelete ? `<span class="sheet-tab-close" data-delete-sheet="${escapeHtml(name)}" title="Delete sheet ${escapeHtml(name)}">×</span>` : ''}
        </div>`
      )
      .join('');
  }

  // ============================================================================
  // GRID RENDERING (virtualized rows, frozen panes, row heights, hidden rows/cols,
  // Excel number formats and conditional formatting)
  // ============================================================================
  const VIRTUAL_THRESHOLD = 250;   // visible rows above which only a window is rendered
  const OVERSCAN_ROWS = 14;
  // rows are added / dropped as soon as fewer than this many are left beyond the screen: small, even
  // steps while scrolling instead of a big rebuild every so often
  const MIN_BUFFER_ROWS = 8;
  const COL_VIRTUAL_THRESHOLD = 40; // visible columns above which only the columns on screen are rendered
  const OVERSCAN_COLS = 10;
  const DEFAULT_ROW_PX = 20;
  const HEADER_ROW_PX = 24;
  const ROW_HEADER_PX = 44;
  const view = {
    sheetName: null, visRows: [], offsets: [], visCols: [], colLeft: {}, colPx: {},
    frozenRows: 0, frozenCols: 0, virtual: false, winStart: 0, winEnd: -1,
    mergeInfo: null, cfIndex: null
  };

  const colWidthPx = (sheet, colStr) => Math.max(10, Math.round((sheet.colWidths?.[colStr] || 8.43) * 7 + 5));
  const rowHeightPx = (sheet, r) => {
    const h = sheet.rowHeights && sheet.rowHeights[r];
    return h ? Math.max(1, Math.round(h * 96 / 72)) : DEFAULT_ROW_PX;
  };

  function zoomFactor() { return zoomLevel / 100; }

  function buildConditionalIndex(sheet) {
    const byCol = new Map();
    const list = sheet.condFormats || [];
    list.forEach((cf, cfIdx) => {
      const rects = cf.ranges.map(r => {
        const [a, b] = r.split(':').map(parseCoord);
        if (!a) return null;
        const e = b || a;
        return { r1: Math.min(a.row, e.row), r2: Math.max(a.row, e.row), c1: Math.min(a.col, e.col), c2: Math.max(a.col, e.col) };
      }).filter(Boolean);
      if (!rects.length) return;
      const anchor = { r: rects[0].r1, c: rects[0].c1 };
      for (const rect of rects) {
        for (let c = rect.c1; c <= rect.c2; c++) {
          if (!byCol.has(c)) byCol.set(c, []);
          byCol.get(c).push({ rect, cf, cfIdx, anchor });
        }
      }
    });
    return byCol;
  }

  function conditionalStyleFor(sheet, r, c, value) {
    if (!view.cfIndex) return null;
    const entries = view.cfIndex.get(c);
    if (!entries) return null;
    const matches = [];
    for (const en of entries) {
      if (r < en.rect.r1 || r > en.rect.r2) continue;
      for (const rule of en.cf.rules) matches.push({ rule, anchor: en.anchor });
    }
    if (!matches.length) return null;
    matches.sort((a, b) => (a.rule.priority || 0) - (b.rule.priority || 0));
    const { compareXl, isErr } = window.ExcelUtils;
    const evalF = (f, anchor) => engine.evaluateRelative(f, activeSheet, anchor.r, anchor.c, r, c);
    const out = {};
    for (const { rule, anchor } of matches) {
      let hit = false;
      try {
        if (rule.type === 'expression') {
          const v = evalF(rule.formulas[0], anchor);
          hit = !isErr(v) && (v === true || (typeof v === 'number' && v !== 0));
        } else {
          const cellV = (value === '' || value === null || value === undefined) ? 0 : value;
          if (isErr(cellV) || (typeof cellV === 'string' && cellV.startsWith('#') && sheet.cells[`${indexToCol(c)}${r}`]?.e)) continue;
          const a = evalF(rule.formulas[0], anchor);
          const b = rule.formulas[1] !== undefined ? evalF(rule.formulas[1], anchor) : null;
          if (isErr(a) || isErr(b)) continue;
          const cmp = x => compareXl(cellV, x === null || x === undefined ? 0 : x);
          switch (rule.operator) {
            case 'equal': hit = cmp(a) === 0; break;
            case 'notEqual': hit = cmp(a) !== 0; break;
            case 'greaterThan': hit = cmp(a) > 0; break;
            case 'lessThan': hit = cmp(a) < 0; break;
            case 'greaterThanOrEqual': hit = cmp(a) >= 0; break;
            case 'lessThanOrEqual': hit = cmp(a) <= 0; break;
            case 'between': { const lo = compareXl(a, b) <= 0 ? a : b; const hi = lo === a ? b : a; hit = cmp(lo) >= 0 && cmp(hi) <= 0; break; }
            case 'notBetween': { const lo = compareXl(a, b) <= 0 ? a : b; const hi = lo === a ? b : a; hit = cmp(lo) < 0 || cmp(hi) > 0; break; }
            default: hit = false;
          }
        }
      } catch (e) {
        hit = false;
      }
      if (hit) {
        for (const [k, v] of Object.entries(rule.style || {})) if (!(k in out)) out[k] = v;
        if (rule.stopIfTrue) break;
      }
    }
    return Object.keys(out).length ? out : null;
  }

  function cellDisplay(cellObj, style) {
    const raw = cellObj && cellObj.v !== undefined && cellObj.v !== null ? cellObj.v : '';
    if (cellObj && cellObj.e) return { text: String(raw), kind: 'error', color: null };
    if (raw === '') return { text: '', kind: 'blank', color: null };
    if (typeof raw === 'boolean') return { text: raw ? 'TRUE' : 'FALSE', kind: 'bool', color: null };
    if (typeof raw === 'number' && style && style.numFmt) return { text: String(formatCellDisplay(raw, style)), kind: 'num', color: null };
    const fmt = style && style.nf;
    const r = window.ExcelNumberFormat.formatValue(raw, fmt);
    return { text: r.text, kind: typeof raw === 'number' ? 'num' : 'text', color: r.color };
  }

  // ============================================================================
  // AUTOFILTER (Excel-style: header dropdowns, value checklist, sort, clear)
  // ============================================================================
  function parseRef(ref) {
    const [a, b] = String(ref).split(':').map(parseCoord);
    if (!a) return null;
    const e = b || a;
    return { r1: Math.min(a.row, e.row), r2: Math.max(a.row, e.row), c1: Math.min(a.col, e.col), c2: Math.max(a.col, e.col) };
  }

  function cellText(sheet, r, c) {
    const cellObj = sheet.cells[`${indexToCol(c)}${r}`];
    return cellDisplay(cellObj, styleAt(sheet, r, c)).text;
  }

  function wildcardRe(pattern) {
    let re = '';
    for (let i = 0; i < pattern.length; i++) {
      const ch = pattern[i];
      if (ch === '~' && i + 1 < pattern.length) { re += pattern[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); continue; }
      re += ch === '*' ? '[\\s\\S]*' : ch === '?' ? '[\\s\\S]' : ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
    return new RegExp(`^${re}$`, 'i');
  }

  function filterColumnPasses(spec, sheet, r, c) {
    const text = cellText(sheet, r, c);
    if (spec.values || spec.blanks) {
      if (text === '') return !!spec.blanks;
      const low = text.toLowerCase();
      return (spec.values || []).some(v => String(v).toLowerCase() === low);
    }
    if (spec.custom && spec.custom.length) {
      const raw = sheet.cells[`${indexToCol(c)}${r}`]?.v;
      const test = ({ op, val }) => {
        const n = Number(val);
        const numeric = typeof raw === 'number' && val !== '' && Number.isFinite(n);
        if (op === 'equal' || op === 'notEqual') {
          const hit = /[*?]/.test(String(val)) ? wildcardRe(String(val)).test(text) : (numeric ? raw === n : text.toLowerCase() === String(val).toLowerCase());
          return op === 'equal' ? hit : !hit;
        }
        const a = numeric ? raw : text.toLowerCase();
        const b = numeric ? n : String(val).toLowerCase();
        return op === 'greaterThan' ? a > b : op === 'greaterThanOrEqual' ? a >= b : op === 'lessThan' ? a < b : op === 'lessThanOrEqual' ? a <= b : true;
      };
      return spec.and ? spec.custom.every(test) : spec.custom.some(test);
    }
    return true;
  }

  function recomputeFilterHidden(sheet) {
    const hidden = new Set();
    for (const f of sheet.filters || []) {
      const rg = parseRef(f.ref);
      if (!rg) continue;
      const cols = Object.entries(f.columns || {});
      if (!cols.length) continue;
      for (let r = rg.r1 + 1; r <= rg.r2; r++) {
        for (const [colId, spec] of cols) {
          if (!filterColumnPasses(spec, sheet, r, rg.c1 + Number(colId))) { hidden.add(r); break; }
        }
      }
    }
    sheet.filterHiddenRows = [...hidden].sort((a, b) => a - b);
  }

  function filterHeaderMap(sheet) {
    const map = new Map();
    (sheet.filters || []).forEach((f, fi) => {
      const rg = parseRef(f.ref);
      if (!rg) return;
      for (let c = rg.c1; c <= rg.c2; c++) {
        map.set(`${indexToCol(c)}${rg.r1}`, { fi, colId: c - rg.c1, active: !!(f.columns && f.columns[String(c - rg.c1)]) });
      }
    });
    return map;
  }

  let afMenu = null;
  function closeFilterMenu() {
    if (afMenu) { afMenu.remove(); afMenu = null; }
  }

  function openFilterMenu(btn) {
    closeFilterMenu();
    const sheet = workbook.sheets[activeSheet];
    const [fi, colId] = btn.dataset.af.split(':').map(Number);
    const f = sheet.filters[fi];
    const rg = parseRef(f.ref);
    const col = rg.c1 + colId;
    const header = cellText(sheet, rg.r1, col) || indexToCol(col);
    const current = (f.columns || {})[String(colId)];

    // values visible under the other columns' filters
    const others = Object.entries(f.columns || {}).filter(([k]) => Number(k) !== colId);
    const counts = new Map();
    let hasBlank = false;
    for (let r = rg.r1 + 1; r <= rg.r2; r++) {
      if (others.some(([k, spec]) => !filterColumnPasses(spec, sheet, r, rg.c1 + Number(k)))) continue;
      const t = cellText(sheet, r, col);
      if (t === '') { hasBlank = true; continue; }
      const key = t.toLowerCase();
      if (!counts.has(key)) {
        const raw = sheet.cells[`${indexToCol(col)}${r}`]?.v;
        counts.set(key, { text: t, num: typeof raw === 'number' ? raw : null });
      }
    }
    const items = [...counts.values()].sort((a, b) => {
      if (a.num !== null && b.num !== null) return a.num - b.num;
      if (a.num !== null) return -1;
      if (b.num !== null) return 1;
      return a.text.localeCompare(b.text, 'es', { sensitivity: 'base' });
    });
    const isChecked = t => {
      if (!current) return true;
      if (current.values || current.blanks) return (current.values || []).some(v => String(v).toLowerCase() === t.toLowerCase());
      return filterValueByCustom(current, t);
    };
    const filterValueByCustom = () => true;

    afMenu = document.createElement('div');
    afMenu.className = 'af-menu no-print';
    afMenu.innerHTML = `
      <button type="button" class="af-action" data-af-act="asc">↑ Ordenar de A a Z</button>
      <button type="button" class="af-action" data-af-act="desc">↓ Ordenar de Z a A</button>
      <div class="af-sep"></div>
      <button type="button" class="af-action" data-af-act="clear" ${current ? '' : 'disabled'}>✕ Borrar filtro de "${escapeHtml(header)}"</button>
      <div class="af-sep"></div>
      <input type="search" class="af-search" placeholder="Buscar" autocomplete="off" />
      <div class="af-list">
        <label class="af-item af-all"><input type="checkbox" data-af-all /> (Seleccionar todo)</label>
        ${items.map((it, i) => `<label class="af-item" data-text="${escapeHtml(it.text.toLowerCase())}"><input type="checkbox" data-af-val="${i}" ${isChecked(it.text) ? 'checked' : ''} /> ${escapeHtml(it.text)}</label>`).join('')}
        ${hasBlank ? `<label class="af-item" data-text="(vacías)"><input type="checkbox" data-af-blank ${!current || current.blanks ? 'checked' : ''} /> (Vacías)</label>` : ''}
      </div>
      <div class="af-footer">
        <button type="button" class="af-ok" data-af-act="ok">Aceptar</button>
        <button type="button" class="af-cancel" data-af-act="cancel">Cancelar</button>
      </div>`;
    document.body.appendChild(afMenu);
    const rect = btn.getBoundingClientRect();
    const menuW = 260;
    afMenu.style.left = `${Math.max(8, Math.min(window.innerWidth - menuW - 8, rect.left))}px`;
    afMenu.style.top = `${Math.min(window.innerHeight - 420, rect.bottom + 2)}px`;

    const boxes = () => [...afMenu.querySelectorAll('[data-af-val], [data-af-blank]')];
    const allBox = afMenu.querySelector('[data-af-all]');
    const syncAll = () => {
      const vis = boxes().filter(b => b.closest('.af-item').style.display !== 'none');
      allBox.checked = vis.length > 0 && vis.every(b => b.checked);
      allBox.indeterminate = !allBox.checked && vis.some(b => b.checked);
    };
    syncAll();
    allBox.addEventListener('change', () => {
      boxes().forEach(b => { if (b.closest('.af-item').style.display !== 'none') b.checked = allBox.checked; });
      syncAll();
    });
    afMenu.querySelector('.af-list').addEventListener('change', e => { if (!e.target.matches('[data-af-all]')) syncAll(); });
    afMenu.querySelector('.af-search').addEventListener('input', e => {
      const q = e.target.value.trim().toLowerCase();
      afMenu.querySelectorAll('.af-item:not(.af-all)').forEach(el => {
        el.style.display = !q || el.dataset.text.includes(q) ? '' : 'none';
      });
      // like Excel: searching selects only the matches
      if (q) boxes().forEach(b => { b.checked = b.closest('.af-item').style.display !== 'none'; });
      syncAll();
    });
    afMenu.addEventListener('click', e => {
      const act = e.target.closest('[data-af-act]')?.dataset.afAct;
      if (!act) return;
      if (act === 'cancel') return closeFilterMenu();
      if (act === 'asc' || act === 'desc') { closeFilterMenu(); return sortFilterRange(fi, colId, act === 'desc'); }
      pushUndoState([activeSheet]);
      f.columns = f.columns || {};
      if (act === 'clear') delete f.columns[String(colId)];
      if (act === 'ok') {
        const selected = boxes().filter(b => b.matches('[data-af-val]') && b.checked).map(b => items[Number(b.dataset.afVal)].text);
        const blankBox = afMenu.querySelector('[data-af-blank]');
        const blanks = blankBox ? blankBox.checked : false;
        const all = selected.length === items.length && (!hasBlank || blanks);
        if (all) delete f.columns[String(colId)];
        else f.columns[String(colId)] = blanks ? { values: selected, blanks: true } : { values: selected };
      }
      closeFilterMenu();
      recomputeFilterHidden(sheet);
      rememberFilters(WB_KEY, activeSheet, sheet); // this computer only
      recalcSoon(); // SUBTOTAL / AGGREGATE skip the rows the filter hides
      renderSheet();
      updateStatusMetrics();
      saveWorkbookState();
    });
    setTimeout(() => afMenu && afMenu.querySelector('.af-search').focus(), 0);
  }

  // Sort the visible rows of a filter range by one column (hidden rows stay where they are)
  function sortFilterRange(fi, colId, desc) {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    if (waitWhileUpdating()) return;
    const sheet = workbook.sheets[activeSheet];
    const f = sheet.filters[fi];
    const rg = parseRef(f.ref);
    const keyCol = rg.c1 + colId;
    const hidden = new Set([...(sheet.hiddenRows || []), ...(sheet.filterHiddenRows || [])]);
    const rows = [];
    for (let r = rg.r1 + 1; r <= rg.r2; r++) if (!hidden.has(r)) rows.push(r);
    const keyOf = r => {
      const c = sheet.cells[`${indexToCol(keyCol)}${r}`];
      const v = c && c.v !== undefined && c.v !== null ? c.v : '';
      return v;
    };
    const rank = v => (v === '' ? 3 : typeof v === 'number' ? 0 : typeof v === 'boolean' ? 2 : 1);
    const order = rows.slice().sort((a, b) => {
      const va = keyOf(a), vb = keyOf(b);
      const ra = rank(va), rb = rank(vb);
      if (ra === 3 || rb === 3) return ra === rb ? a - b : (ra === 3 ? 1 : -1); // blanks always last
      let cmp = ra - rb;
      if (cmp === 0) cmp = ra === 0 ? va - vb : String(va).localeCompare(String(vb), 'es', { sensitivity: 'base' });
      if (cmp === 0) return a - b;
      return desc ? -cmp : cmp;
    });
    pushUndoState([activeSheet]);
    const snapshot = {};
    for (const r of rows) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        const coord = `${indexToCol(c)}${r}`;
        snapshot[coord] = sheet.cells[coord] ? JSON.parse(JSON.stringify(sheet.cells[coord])) : null;
      }
    }
    rows.forEach((destRow, i) => {
      const srcRow = order[i];
      for (let c = rg.c1; c <= rg.c2; c++) {
        const src = snapshot[`${indexToCol(c)}${srcRow}`];
        const destCoord = `${indexToCol(c)}${destRow}`;
        if (!src) { delete sheet.cells[destCoord]; continue; }
        if (src.f) { src.f = shiftFormula(src.f, destRow - srcRow, 0); src.v = ''; }
        sheet.cells[destCoord] = src;
      }
    });
    engine.recalculateAll();
    renderSheet();
    updateStatusMetrics();
    saveWorkbookState();
    showToast(`Ordenado ${desc ? 'de Z a A' : 'de A a Z'}`);
  }

  // Reunion: flower rows whose numbers are all 0 (or empty) are hidden automatically;
  // sheet.showZeroRows (button "Flores en 0") shows them again
  function zeroRowsArea(sheet) {
    if (WB_KEY !== 'reunion' || activeSheet !== 'Reunion' || sheet !== workbook.sheets.Reunion) return null;
    const ref = (sheet.filters && sheet.filters[0] && sheet.filters[0].ref) || 'A2:BK209';
    const [a, b] = ref.split(':').map(parseCoord);
    if (!a || !b) return null;
    return { r1: a.row + 1, r2: b.row, c1: a.col + 1, c2: b.col };
  }
  function zeroRows(sheet, hiddenCols) {
    const area = zeroRowsArea(sheet);
    if (!area || !engine) return [];
    const cols = [];
    for (let c = area.c1; c <= area.c2; c++) if (!hiddenCols.has(indexToCol(c))) cols.push(indexToCol(c));
    const out = [];
    for (let r = area.r1; r <= area.r2; r++) {
      const label = sheet.cells[`A${r}`];
      if (!label || label.v === undefined || label.v === '') continue;
      // stored values (formulas keep their last result there): no engine lookups per cell
      const allZero = cols.every(col => {
        const cell = sheet.cells[`${col}${r}`];
        const v = cell ? cell.v : undefined;
        return v === 0 || v === '' || v === null || v === undefined;
      });
      if (allZero) out.push(r);
    }
    return out;
  }
  function updateZeroRowsButton(sheet, count) {
    const btn = document.getElementById('btnZeroRows');
    if (!btn) return;
    const area = zeroRowsArea(sheet);
    btn.style.display = area ? '' : 'none';
    if (!area) return;
    const hidden = !sheet.showZeroRows;
    btn.classList.toggle('checked', hidden);
    btn.querySelector('.chk').textContent = hidden ? '✓' : '';
    btn.querySelector('.lbl').textContent = `Ocultar flores en 0 (${count})`;
  }

  // Requerimiento Vs Proyeccion, the 3 "Weeks x FechaProduccion" sheets: the flower column and the week
  // header rows of their pivot stay fixed while scrolling (only on screen; nothing is saved in the sheet,
  // and a freeze the sheet already has wins). Rows: down to the last header row of the table
  // (one per column field, plus one for the values' names when there are several), columns: the
  // row labels (A in compact layout)
  const PIVOT_FREEZE_SHEETS = new Set(['Weeks x FechaProduccion', 'Weeks x FechaProduccion Dias', 'Weeks x FechaProduccion Orders', 'Table Galleria', 'Probando']);
  function pivotHeaderFreeze(sheetName) {
    if (!PIVOT_FREEZE_SHEETS.has(sheetName)) return null;
    const p = (workbook.pivots || []).find(pv => pv.sheet === sheetName);
    const m = p && /^([A-Z]+)(\d+)/.exec(String(p.location || ''));
    if (!m) return null;
    const colFields = (p.cols || []).length;
    const valuesInRows = (p.rows || []).includes('__values') && p.layout === 'compact';
    const multiValues = (p.values || []).length > 1 && !valuesInRows;
    // Probando (Reunion view in columns): one more header row, the Inv · Min · Inv.Dispo · Cor … labels
    const reuCols = p.id === 'pv_probando' && (p.layout || 'compact') === 'compact' && colFields >= 2 && (p.values || []).length === 1 && !valuesInRows;
    const rows = Number(m[2]) + colFields + ((multiValues || reuCols) && colFields ? 1 : 0);
    const cols = colToIndex(m[1]) - 1 + (p.layout === 'compact' ? 1 : Math.max(1, (p.rows || []).length));
    return { rows, cols };
  }

  // on those same sheets the row-label column (A) takes the width of its longest visible text
  // (flowers, and their colors when a + is open) instead of the wide width saved from Excel.
  // Only on screen; the saved width is not changed
  let measureCtx = null;
  function textPx(text, style, baseFont) {
    if (!measureCtx) measureCtx = document.createElement('canvas').getContext('2d');
    const size = style && style.fontSize ? `${Math.max(6, Math.min(72, Number(style.fontSize) || 11))}pt` : baseFont.size;
    const family = style && style.fontFamily && FONT_FAMILY_WHITELIST.has(style.fontFamily) ? `'${style.fontFamily}',sans-serif` : baseFont.family;
    measureCtx.font = `${style && style.italic ? 'italic ' : ''}${style && style.bold ? 700 : baseFont.weight} ${size} ${family}`;
    return measureCtx.measureText(text).width;
  }
  function pivotLabelColPx(sheet, sheetName, hiddenRows) {
    if (!PIVOT_FREEZE_SHEETS.has(sheetName)) return null;
    const p = (workbook.pivots || []).find(pv => pv.sheet === sheetName);
    const m = p && p.layout === 'compact' && /^([A-Z]+)(\d+)/.exec(String(p.location || ''));
    if (!m) return null;
    const col = colToIndex(m[1]);
    const gridEl = document.getElementById('excelGrid');
    const cs = gridEl ? getComputedStyle(gridEl) : null;
    const baseFont = { size: cs ? cs.fontSize : '13px', family: cs ? cs.fontFamily : 'sans-serif', weight: cs ? cs.fontWeight : 400 };
    // the Corte Diario / Corte Semanal buttons sit in this column too
    measureCtx = measureCtx || document.createElement('canvas').getContext('2d');
    measureCtx.font = `600 11px ${baseFont.family}`;
    let px = measureCtx.measureText('Corte Diario').width + measureCtx.measureText('Corte Semanal').width + 2 * 18 + 4;
    for (let r = 1; r <= sheet.maxRow; r++) {
      if (hiddenRows.has(r)) continue;
      const text = cellText(sheet, r, col);
      if (!text) continue;
      const style = styleAt(sheet, r, col);
      const indent = style && style.indent ? Math.min(15, Number(style.indent) || 0) * 12 : 0;
      // + / - (16px) or the filter arrow (20px) beside the text
      px = Math.max(px, textPx(text, style, baseFont) + indent + 22);
    }
    return Math.ceil(px + 12);
  }

  // keepRows: the rows already built stay cached (refreshValues decides which ones to drop)
  function computeLayout(sheet, keepRows = false) {
    const hiddenRows = new Set([...(sheet.hiddenRows || []), ...(sheet.filterHiddenRows || [])]);
    const hiddenCols = new Set(sheet.hiddenCols || []);
    if (!keepRows) view.rowCache = new Map(); // data or layout may have changed: rows are rebuilt
    const zeros = zeroRows(sheet, hiddenCols);
    if (!sheet.showZeroRows) zeros.forEach(r => hiddenRows.add(r));
    updateZeroRowsButton(sheet, zeros.length);
    updateUnlockButton();
    const visRows = [];
    const offsets = [0];
    for (let r = 1; r <= sheet.maxRow; r++) {
      if (hiddenRows.has(r)) continue;
      visRows.push(r);
      offsets.push(offsets[offsets.length - 1] + rowHeightPx(sheet, r));
    }
    const visCols = [];
    const colLeft = {};
    const colPx = {};
    let left = ROW_HEADER_PX;
    let colOrder = [];
    for (let c = 1; c <= sheet.maxCol; c++) colOrder.push(c);
    // expandable day columns (weeks.js) are shown next to their week, not at their real position
    if (window.MauriWeeks) colOrder = window.MauriWeeks.orderColumns(sheet, colOrder);
    const labelPx = pivotLabelColPx(sheet, activeSheet, hiddenRows);
    const labelCol = labelPx ? colToIndex(/^([A-Z]+)/.exec((workbook.pivots || []).find(pv => pv.sheet === activeSheet).location)[1]) : 0;
    for (const c of colOrder) {
      const colStr = indexToCol(c);
      if (hiddenCols.has(colStr)) continue;
      visCols.push(c);
      colLeft[c] = left;
      colPx[c] = c === labelCol ? Math.min(colWidthPx(sheet, colStr), labelPx) : colWidthPx(sheet, colStr);
      if (window.MauriReq) colPx[c] = Math.max(colPx[c], window.MauriReq.minColPx(activeSheet, sheet, c));
      left += colPx[c];
    }
    const pinned = (sheet.freeze && (sheet.freeze.rows || sheet.freeze.cols)) ? null : pivotHeaderFreeze(activeSheet);
    const fr = pinned ? pinned.rows : sheet.freeze ? sheet.freeze.rows || 0 : 0;
    const fc = pinned ? pinned.cols : sheet.freeze ? sheet.freeze.cols || 0 : 0;
    const colIdx = new Map(visCols.map((c, i) => [c, i]));
    const rowIdx = new Map(visRows.map((r, i) => [r, i]));
    const nFrozenCols = visCols.filter(c => c <= fc).length;
    Object.assign(view, {
      sheetName: activeSheet, visRows, offsets, visCols, colLeft, colPx, colIdx, rowIdx, nFrozenCols,
      totalWidth: left,
      colVirtual: visCols.length > COL_VIRTUAL_THRESHOLD,
      frozenRows: visRows.filter(r => r <= fr).length,
      frozenCols: fc,
      virtual: visRows.length > VIRTUAL_THRESHOLD,
      mergeInfo: buildMergeMap(sheet),
      hiddenRows, hiddenCols,
      cfIndex: buildConditionalIndex(sheet),
      filterHeaders: filterHeaderMap(sheet)
    });
  }

  function visibleSpan(list, hiddenSet, from, to, isCol) {
    let n = 0;
    for (let i = from; i <= to; i++) if (!hiddenSet.has(isCol ? indexToCol(i) : i)) n++;
    return n;
  }

  function renderRowHtml(sheet, r, frozenTop) {
    const { skipCells, spanMap } = view.mergeInfo;
    const h = rowHeightPx(sheet, r);
    const stickyRow = frozenTop !== null;
    const rowSticky = stickyRow ? `position:sticky;top:${frozenTop}px;z-index:9;` : '';
    let tr = `<tr data-row="${r}" style="height:${h}px">`;
    tr += `<th class="row-header" data-row="${r}" style="${stickyRow ? `top:${frozenTop}px;z-index:12;` : ''}">${r}</th>`;
    const cw = view.colWin;
    for (let k = 0; k < cw.cols.length; k++) {
      if (k === cw.nFrozen && cw.leftPad > 0) tr += `<td class="h-spacer" style="width:${cw.leftPad}px"></td>`;
      const c = cw.cols[k];
      const colStr = indexToCol(c);
      const coord = `${colStr}${r}`;
      if (skipCells.has(coord)) continue;
      const span = spanMap[coord];
      let spanAttrs = '';
      if (span) {
        let cs = 0; // columns of the block that are rendered
        for (let x = c; x < c + span.colspan; x++) if (cw.set.has(x)) cs++;
        const rs = visibleSpan(null, view.hiddenRows, r, r + span.rowspan - 1, false);
        if (cs > 1) spanAttrs += ` colspan="${cs}"`;
        if (rs > 1) spanAttrs += ` rowspan="${rs}"`;
      }
      const cellObj = sheet.cells[coord];
      const style = styleAt(sheet, r, c);
      const disp = cellDisplay(cellObj, style);
      let cond = conditionalStyleFor(sheet, r, c, cellObj ? cellObj.v : null);
      // Plan de cosecha: Flor in light red while its combination is not homologated (homolog.js)
      const hm = window.MauriHomolog && window.MauriHomolog.cellStyle(activeSheet, r, colStr, sheet);
      if (hm) cond = { ...(cond || {}), ...hm };
      // Plan de cosecha: TOTAL PRO in light blue when it has a number (days captured with +); not its column total
      if (r >= 5 && cellObj && typeof cellObj.v === 'number' && cellObj.v !== 0 && totalProColsFast(activeSheet, sheet).includes(c)
        && !(cellObj.f && new RegExp(`SUM\\(\\$?${colStr}\\$?\\d+:\\$?${colStr}\\$?\\d+\\)`, 'i').test(cellObj.f))) {
        cond = { ...(cond || {}), bg: '#dbeafe' };
      }
      // Requerimiento Vs Proyeccion: highlight negative pivot values only in
      // the Weeks x FechaProduccion table. Keep the warning local to the cell.
      if (
        activeSheet === 'Weeks x FechaProduccion' &&
        cellObj && typeof cellObj.v === 'number' && cellObj.v < 0 &&
        !(cellObj.s && cellObj.s.bg === '#fcd5b4') && // orange = covered by the previous week's remanente (pivot.js)
        window.MauriPivot && window.MauriPivot.pivotAt &&
        window.MauriPivot.pivotAt(activeSheet, coord)
      ) {
        cond = { ...(cond || {}), bg: '#fde2e2', color: '#b91c1c' };
      }
      const merged = cond ? { ...(style || {}), ...cond } : style;
      // cells draw their own borders (separate model, so sticky panes keep them): a shared edge is drawn
      // once, as the bottom/right of the visible cell before it. When hidden rows/columns sit in between,
      // that cell only knows its own bottom/right, so this cell keeps the line otherwise.
      const edge = getEffectiveBorder(sheet, c, r, span ? span.rowspan : 1, span ? span.colspan : 1);
      const bOf = (cc, rr) => { const st = styleAt(sheet, rr, cc); return (st && st.border) || {}; };
      const prevRow = view.visRows[view.rowIdx.get(r) - 1];
      if (prevRow === r - 1) edge.top = false;
      else if (prevRow !== undefined && edge.top && (bOf(c, prevRow).bottom || bOf(c, prevRow + 1).top)) edge.top = false;
      const prevCol = view.visCols[view.colIdx.get(c) - 1];
      if (prevCol === c - 1) edge.left = false;
      else if (prevCol !== undefined && edge.left && (bOf(prevCol, r).right || bOf(prevCol + 1, r).left)) edge.left = false;
      let styleAttr = buildCellStyleAttr(merged, edge);
      const extra = [];
      if (disp.color && !(cond && cond.color)) extra.push(`color:${disp.color}`);
      const frozenCol = c <= view.frozenCols;
      if (frozenCol) extra.push(`position:sticky;left:${view.colLeft[c]}px;z-index:${stickyRow ? 11 : 7}`);
      else if (stickyRow) extra.push(rowSticky.slice(0, -1));
      if (extra.length) {
        styleAttr = styleAttr
          ? styleAttr.replace(/"$/, `;${extra.join(';')}"`)
          : ` style="${extra.join(';')}"`;
      }
      if (frozenCol && stickyRow) styleAttr = styleAttr.replace(/"$/, `;top:${frozenTop}px"`);
      const cls = [];
      if (disp.kind === 'num') cls.push('num-cell');
      else if (disp.kind === 'error' || disp.kind === 'bool') cls.push('center-cell');
      if (frozenCol) cls.push('frozen-col');
      if (frozenCol && c === view.frozenCols) cls.push('frozen-col-edge');
      if (stickyRow && r === view.visRows[view.frozenRows - 1]) cls.push('frozen-row-edge');
      const af = view.filterHeaders && view.filterHeaders.get(coord);
      const afBtn = af ? `<button type="button" class="af-btn${af.active ? ' active' : ''}" data-af="${af.fi}:${af.colId}" title="Filtro">${af.active ? '⏷' : '▾'}</button>` : '';
      if (af) cls.push('af-header');
      // Plan de cosecha: small Req box from Reunion inside day / week cells (reqbadges.js)
      const reqBadge = (window.MauriPivot && window.MauriPivot.cellExtra ? window.MauriPivot.cellExtra(activeSheet, r, c) : '') // pivot +/-
        + (window.MauriReq ? window.MauriReq.cellExtra(activeSheet, r, c, sheet) : '')
        + (window.MauriCorMarks ? window.MauriCorMarks.cellExtra(activeSheet, r, c, sheet) : ''); // Reunion: Cor changed in Plan de cosecha
      if (reqBadge) cls.push('has-req');
      if (window.MauriWeeks && window.MauriWeeks.weekMismatch(activeSheet, r, c, sheet)) cls.push('wk-off'); // days don't add up to the week
      const simTitle = window.MauriSim ? window.MauriSim.cellTitle(activeSheet, coord) : ''; // sim.js: celda cambiada por la simulación
      if (simTitle) cls.push(simTitle.startsWith('Simulación · Nuevo') ? 'sim-cell sim-new' : 'sim-cell');
      tr += `<td data-coord="${coord}"${spanAttrs}${cls.length ? ` class="${cls.join(' ')}"` : ''}${simTitle ? ` title="${escapeHtml(simTitle)}"` : ''}${styleAttr}>${reqBadge}${escapeHtml(disp.text)}${afBtn}</td>`;
    }
    if (cw.rightPad > 0) tr += `<td class="h-spacer" style="width:${cw.rightPad}px"></td>`;
    return tr + '</tr>';
  }

  // Columns rendered for the current horizontal scroll: frozen ones + the ones on screen (with margin)
  function computeColWindow() {
    const { visCols, colLeft, colPx, nFrozenCols: nf } = view;
    const n = visCols.length;
    let cs = nf, ce = n - 1, coreS = nf, coreE = n - 1;
    if (view.colVirtual && n > nf) {
      const vp = document.getElementById('spreadsheetViewport');
      const z = zoomFactor();
      const frozenW = nf ? colLeft[visCols[nf]] - ROW_HEADER_PX : 0;
      const target = vp.scrollLeft / z + ROW_HEADER_PX + frozenW;
      const width = vp.clientWidth / z;
      let lo = nf, hi = n - 1;
      while (lo < hi) {
        const mid = (lo + hi) >> 1;
        if (colLeft[visCols[mid]] + colPx[visCols[mid]] <= target) lo = mid + 1; else hi = mid;
      }
      let endIdx = lo;
      while (endIdx < n - 1 && colLeft[visCols[endIdx]] < target + width) endIdx++;
      coreS = lo; coreE = endIdx;
      cs = Math.max(nf, lo - OVERSCAN_COLS);
      ce = Math.min(n - 1, endIdx + OVERSCAN_COLS);
      // never cut a merged block: start at the anchor of any merge crossing the window's left edge
      const startCol = visCols[cs];
      for (const m of workbook.sheets[activeSheet].merges || []) {
        const [a, b] = m.split(':').map(parseCoord);
        if (a && b && a.col < startCol && b.col >= startCol && view.colIdx.has(a.col)) cs = Math.max(nf, Math.min(cs, view.colIdx.get(a.col)));
      }
    }
    const cols = visCols.slice(0, nf).concat(visCols.slice(cs, ce + 1));
    const firstScrollLeft = n > nf ? colLeft[visCols[nf]] : view.totalWidth;
    const leftPad = cs > nf ? colLeft[visCols[cs]] - firstScrollLeft : 0;
    const rightPad = ce < n - 1 ? view.totalWidth - colLeft[visCols[ce + 1]] : 0;
    return { cs, ce, coreS, coreE, nFrozen: nf, cols, set: new Set(cols), leftPad, rightPad };
  }

  function renderHead(sheet) {
    const cw = view.colWin;
    let headHtml = '<tr><th class="corner-header" title="Select all cells">◢</th>';
    cw.cols.forEach((c, k) => {
      if (k === cw.nFrozen && cw.leftPad > 0) headHtml += `<th class="h-spacer" style="width:${cw.leftPad}px;min-width:${cw.leftPad}px"></th>`;
      const colStr = indexToCol(c);
      const w = view.colPx[c];
      const frozen = c <= view.frozenCols ? `position:sticky;left:${view.colLeft[c]}px;z-index:18;` : '';
      const extraHead = window.MauriWeeks ? window.MauriWeeks.headerHtml(sheet, c) : '';
      headHtml += `<th data-col="${colStr}" style="${frozen}width:${w}px;min-width:${w}px;max-width:${w}px;">${colStr}${extraHead}</th>`;
    });
    if (cw.rightPad > 0) headHtml += `<th class="h-spacer" style="width:${cw.rightPad}px;min-width:${cw.rightPad}px"></th>`;
    headHtml += '</tr>';
    gridHead.innerHTML = headHtml;
  }

  // the horizontal window moved past the rendered columns: rebuild header and rows
  function refreshColWindow() {
    const sheet = workbook.sheets[activeSheet];
    // measure before writing: reading the scroll position after changing the table forces a full relayout
    const win = computeWindow();
    view.colWin = computeColWindow();
    view.rowCache = new Map();
    renderHead(sheet);
    renderBody(win);
  }

  function computeWindow() {
    const vp = document.getElementById('spreadsheetViewport');
    const n = view.visRows.length;
    if (!view.virtual) return { start: view.frozenRows, end: n - 1 };
    const z = zoomFactor();
    const top = vp.scrollTop / z;
    const height = vp.clientHeight / z;
    const frozenH = view.offsets[view.frozenRows];
    // first visible (non-frozen) row index at the scroll position
    let lo = view.frozenRows, hi = n - 1;
    const target = top + frozenH;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (view.offsets[mid + 1] <= target) lo = mid + 1; else hi = mid;
    }
    let start = Math.max(view.frozenRows, lo - OVERSCAN_ROWS);
    let endIdx = lo;
    while (endIdx < n - 1 && view.offsets[endIdx] < target + height) endIdx++;
    const end = Math.min(n - 1, endIdx + OVERSCAN_ROWS);
    const core = { coreStart: lo, coreEnd: endIdx };
    // never cut a merged block: start at the anchor of any merge crossing the window top
    const startRow = view.visRows[start];
    const sheet = workbook.sheets[activeSheet];
    let minRow = startRow;
    for (const m of sheet.merges || []) {
      const [a, b] = m.split(':').map(parseCoord);
      if (a && b && a.row < startRow && b.row >= startRow) minRow = Math.min(minRow, a.row);
    }
    if (minRow < startRow) {
      while (start > view.frozenRows && view.visRows[start] > minRow) start--;
    }
    return { start, end, ...core };
  }

  function renderBody(win = computeWindow()) {
    const sheet = workbook.sheets[activeSheet];
    const { start, end } = win;
    view.winStart = start;
    view.winEnd = end;
    const parts = [];
    // frozen rows (sticky below the column header)
    let frozenTop = HEADER_ROW_PX;
    for (let i = 0; i < view.frozenRows; i++) {
      const r = view.visRows[i];
      parts.push(renderRowHtml(sheet, r, frozenTop));
      frozenTop += rowHeightPx(sheet, r);
    }
    const colCount = view.colWin.cols.length + 3;
    const topPad = view.offsets[start] - view.offsets[view.frozenRows];
    if (view.virtual) parts.push(`<tr class="v-spacer v-top" style="height:${Math.max(0, topPad)}px"><td colspan="${colCount}"></td></tr>`);
    // rows already built since the last full render are reused (scrolling only moves the window)
    for (let i = start; i <= end; i++) parts.push(rowHtmlCached(sheet, view.visRows[i]));
    const bottomPad = view.offsets[view.visRows.length] - view.offsets[end + 1];
    if (view.virtual) parts.push(`<tr class="v-spacer v-bottom" style="height:${Math.max(0, bottomPad)}px"><td colspan="${colCount}"></td></tr>`);
    gridBody.innerHTML = parts.join('');
    schedulePrebuild();
  }

  // While the page is idle the rows just above / below the rendered window are built ahead of time,
  // so scrolling or moving with the keys only inserts ready rows instead of building them mid-frame
  const PREBUILD_ROWS = 80;
  let prebuildPending = false;
  const whenIdle = window.requestIdleCallback
    ? fn => window.requestIdleCallback(fn, { timeout: 1000 })
    : fn => setTimeout(() => fn({ timeRemaining: () => 8 }), 60);
  function schedulePrebuild() {
    if (prebuildPending || !view.virtual) return;
    prebuildPending = true;
    whenIdle(deadline => {
      prebuildPending = false;
      const sheet = workbook && workbook.sheets[activeSheet];
      if (!sheet || view.sheetName !== activeSheet || !view.colWin || inlineEditor) return;
      const cache = view.rowCache || (view.rowCache = new Map());
      const n = view.visRows.length;
      for (let d = 1; d <= PREBUILD_ROWS; d++) {
        for (const i of [view.winEnd + d, view.winStart - d]) {
          if (i < view.frozenRows || i >= n) continue;
          const r = view.visRows[i];
          if (cache.has(r)) continue;
          cache.set(r, renderRowHtml(sheet, r, null));
          if (deadline.timeRemaining() < 3) { schedulePrebuild(); return; }
        }
      }
    });
  }

  // Scrolling a virtualized sheet: only the rows entering / leaving the window change in the DOM
  function rowHtmlCached(sheet, r) {
    const cache = view.rowCache || (view.rowCache = new Map());
    let html = cache.get(r);
    if (html === undefined) { html = renderRowHtml(sheet, r, null); cache.set(r, html); }
    return html;
  }
  function shiftWindow() {
    const sheet = workbook.sheets[activeSheet];
    const { start, end } = computeWindow();
    const oldS = view.winStart, oldE = view.winEnd;
    const topSp = gridBody.querySelector('tr.v-top');
    const botSp = gridBody.querySelector('tr.v-bottom');
    if (!topSp || !botSp || end < oldS || start > oldE) { renderBody(); return; }
    for (let i = oldS; i < start; i++) topSp.nextElementSibling.remove();
    for (let i = oldE; i > end; i--) botSp.previousElementSibling.remove();
    if (start < oldS) {
      const parts = [];
      for (let i = start; i < oldS; i++) parts.push(rowHtmlCached(sheet, view.visRows[i]));
      topSp.insertAdjacentHTML('afterend', parts.join(''));
    }
    if (end > oldE) {
      const parts = [];
      for (let i = oldE + 1; i <= end; i++) parts.push(rowHtmlCached(sheet, view.visRows[i]));
      botSp.insertAdjacentHTML('beforebegin', parts.join(''));
    }
    topSp.style.height = `${Math.max(0, view.offsets[start] - view.offsets[view.frozenRows])}px`;
    botSp.style.height = `${Math.max(0, view.offsets[view.visRows.length] - view.offsets[end + 1])}px`;
    view.winStart = start;
    view.winEnd = end;
    schedulePrebuild();
  }

  // Render Active Sheet Grid
  function renderSheet() {
    closeInlineEditor(false);

    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;

    fitSheetSize(sheet);
    computeLayout(sheet);
    staleRows = false;

    const win = computeWindow(); // before the header changes (see refreshColWindow)
    view.colWin = computeColWindow();
    renderHead(sheet);

    renderBody(win);
    renderSheetImages(sheet);
    highlightSelectedCellInDOM();
  }

  function fitSheetSize(sheet) {
    const lastReal = getLastRealRow(activeSheet);
    sheet.maxCol = Math.max(sheet.maxCol || 20, 20);
    sheet.maxRow = Math.max(sheet.maxRow || 100, lastReal + 40, 100);
  }

  // what decides where every row and column goes: when it is unchanged after an edit, the rows on
  // screen can be patched one by one instead of redrawing the sheet
  function layoutKey(sheet) {
    return [view.sheetName, view.visRows.join(','), view.visCols.join(','), view.totalWidth, view.frozenRows,
      view.frozenCols, (sheet.merges || []).join(), sheet.maxRow].join('|');
  }
  // conditional formats that look at other cells can change color in rows nobody edited
  function condFormatsReadOtherCells(sheet) {
    return (sheet.condFormats || []).some(cf => cf.rules.some(rule =>
      rule.type === 'expression' || (rule.formulas || []).some(f => /[A-Za-z]{1,3}\$?\d|!/.test(String(f)))));
  }

  // After values changed (affected = keys "Sheet!A1" from engine.recalculateCells, null = unknown):
  // only the rows of the active sheet holding an affected cell are rebuilt
  function refreshValues(affected) {
    const sheet = workbook.sheets[activeSheet];
    if (staleRows || !affected || !sheet || view.sheetName !== activeSheet || !view.colWin) { renderSheet(); return; }
    const prefix = `${activeSheet}!`;
    const rows = new Set();
    for (const key of affected) if (key.startsWith(prefix)) rows.add(Number(key.slice(prefix.length).replace(/^[A-Z]+/, '')));
    const before = layoutKey(sheet);
    // the grid only grows: a value below the last rows adds room (same rule as fitSheetSize)
    let lastChanged = 0;
    for (const r of rows) if (r > lastChanged) lastChanged = r;
    sheet.maxRow = Math.max(sheet.maxRow || 100, lastChanged + 40, 100);
    computeLayout(sheet, true);
    if (layoutKey(sheet) !== before) { renderSheet(); return; }
    const cache = view.rowCache;
    const frozen = new Set(view.visRows.slice(0, view.frozenRows));
    if ([...rows].some(r => frozen.has(r))) { view.rowCache = new Map(); renderBody(); highlightSelectedCellInDOM(); return; }
    // conditional formats that look at other cells can recolor rows nobody edited: every row on screen
    // is rebuilt as text, but only the ones that came out different are replaced on the page
    const crossCf = condFormatsReadOtherCells(sheet);
    const check = crossCf ? view.visRows.slice(view.winStart, view.winEnd + 1) : [...rows];
    for (const r of check) {
      const idx = view.rowIdx.get(r);
      const onScreen = idx !== undefined && idx >= view.winStart && idx <= view.winEnd;
      if (!onScreen) { cache.delete(r); continue; }
      const html = renderRowHtml(sheet, r, null);
      if (html === cache.get(r)) continue;
      cache.set(r, html);
      const tr = gridBody.querySelector(`tr[data-row="${r}"]`);
      if (tr) tr.outerHTML = html;
    }
    if (crossCf) { // rows built ahead may be stale: only the ones on screen are kept
      for (const r of [...cache.keys()]) {
        const idx = view.rowIdx.get(r);
        if (idx === undefined || idx < view.winStart || idx > view.winEnd) cache.delete(r);
      }
      schedulePrebuild();
    }
    highlightSelectedCellInDOM();
  }

  // Floating pictures (e.g. the macro button on PegarData); click runs the assigned macro
  const MACRO_BY_NAME = {
    Actualizar_ColumnaT_PegarData: () => window.MauriMacros && window.MauriMacros.actualizarColumnaT(),
    ConsolidarDatos_Rapido_Optimizado: () => window.MauriMacros && window.MauriMacros.consolidarDatos()
  };
  function renderSheetImages(sheet) {
    sheetCanvasWrapper.querySelectorAll('.sheet-image').forEach(el => el.remove());
    for (const img of sheet.images || []) {
      if (view.colLeft[img.col] === undefined) continue;
      const idx = view.visRows.findIndex(r => r >= img.row);
      if (idx < 0) continue;
      const el = document.createElement('img');
      el.className = 'sheet-image';
      el.src = img.src;
      el.alt = img.macro ? `Macro ${img.macro}` : 'Imagen';
      el.draggable = false;
      el.style.left = `${view.colLeft[img.col] + (img.dx || 0)}px`;
      el.style.top = `${HEADER_ROW_PX + view.offsets[idx] + (img.dy || 0)}px`;
      if (img.w) el.style.width = `${img.w}px`;
      if (img.h) el.style.height = `${img.h}px`;
      if (img.macro && MACRO_BY_NAME[img.macro]) {
        el.classList.add('has-macro');
        el.title = `Ejecutar macro ${img.macro}`;
        el.addEventListener('mousedown', e => { e.preventDefault(); e.stopPropagation(); });
        el.addEventListener('click', () => MACRO_BY_NAME[img.macro]());
      }
      sheetCanvasWrapper.appendChild(el);
    }
  }

  // Re-render the row window while scrolling a virtualized sheet
  let scrollRaf = null;
  function onViewportScroll() {
    if ((!view.virtual && !view.colVirtual) || view.sheetName !== activeSheet) return;
    if (scrollRaf) return;
    scrollRaf = requestAnimationFrame(() => {
      scrollRaf = null;
      if (inlineEditor) return;
      if (view.colVirtual) {
        const cw = computeColWindow();
        if (cw.coreS < view.colWin.cs || cw.coreE > view.colWin.ce) {
          refreshColWindow();
          highlightSelectedCellInDOM(false);
          return;
        }
      }
      if (!view.virtual) return;
      const { coreStart, coreEnd } = computeWindow();
      const topOk = coreStart - view.winStart >= MIN_BUFFER_ROWS || view.winStart <= view.frozenRows;
      const bottomOk = view.winEnd - coreEnd >= MIN_BUFFER_ROWS || view.winEnd >= view.visRows.length - 1;
      if (topOk && bottomOk) return; // enough rendered rows around the screen
      shiftWindow();
      highlightSelectedCellInDOM(false);
    });
  }

  // Make sure a row is inside the rendered window (keyboard navigation / Name Box)
  function ensureRowRendered(row) {
    if (!view.virtual) return;
    const idx = view.visRows.indexOf(row);
    if (idx < 0 || idx < view.frozenRows) return;
    if (idx >= view.winStart && idx <= view.winEnd) return;
    const vp = document.getElementById('spreadsheetViewport');
    const z = zoomFactor();
    const frozenH = view.offsets[view.frozenRows];
    vp.scrollTop = Math.max(0, (view.offsets[idx] - frozenH - 60) * z);
    renderBody();
  }

  function getSelectionBounds(startC = selectedCoord, endC = selectionEndCoord) {
    const p1 = parseCoord(startC) || parseCoord('A1');
    const p2 = parseCoord(endC || startC) || p1;
    let minRow = Math.min(p1.row, p2.row);
    let maxRow = Math.max(p1.row, p2.row);
    let minCol = Math.min(p1.col, p2.col);
    let maxCol = Math.max(p1.col, p2.col);

    // Like Excel, a selection always covers whole merged blocks it touches
    const merges = (workbook && workbook.sheets[activeSheet] && workbook.sheets[activeSheet].merges) || [];
    let grown = true;
    while (grown && merges.length) {
      grown = false;
      for (const m of merges) {
        const [a, b] = m.split(':').map(parseCoord);
        if (!a || !b) continue;
        const mr1 = Math.min(a.row, b.row), mr2 = Math.max(a.row, b.row);
        const mc1 = Math.min(a.col, b.col), mc2 = Math.max(a.col, b.col);
        if (mr2 < minRow || mr1 > maxRow || mc2 < minCol || mc1 > maxCol) continue;
        if (mr1 < minRow) { minRow = mr1; grown = true; }
        if (mr2 > maxRow) { maxRow = mr2; grown = true; }
        if (mc1 < minCol) { minCol = mc1; grown = true; }
        if (mc2 > maxCol) { maxCol = mc2; grown = true; }
      }
    }
    const rangeStr = `${indexToCol(minCol)}${minRow}:${indexToCol(maxCol)}${maxRow}`;
    return {
      minRow,
      maxRow,
      minCol,
      maxCol,
      isMulti: minRow !== maxRow || minCol !== maxCol,
      singleMerge: merges.includes(rangeStr) ? rangeStr : null,
      startParsed: p1,
      endParsed: p2
    };
  }

  function findMergeAt(coord) {
    const p = parseCoord(coord);
    const sheet = workbook && workbook.sheets[activeSheet];
    if (!p || !sheet) return null;
    for (const m of sheet.merges || []) {
      const [a, b] = m.split(':').map(parseCoord);
      if (!a || !b) continue;
      const r1 = Math.min(a.row, b.row), r2 = Math.max(a.row, b.row);
      const c1 = Math.min(a.col, b.col), c2 = Math.max(a.col, b.col);
      if (p.row >= r1 && p.row <= r2 && p.col >= c1 && p.col <= c2) {
        return { r1, r2, c1, c2, anchor: `${indexToCol(c1)}${r1}` };
      }
    }
    return null;
  }

  function selectCell(coord, extendSelection = false, scroll = true) {
    const parsed = parseCoord(coord);
    if (!parsed) return;

    if (extendSelection) {
      selectionEndCoord = parsed.coord;
    } else {
      const merge = findMergeAt(parsed.coord);
      selectedCoord = merge ? merge.anchor : parsed.coord;
      selectionEndCoord = selectedCoord;
    }

    const bounds = getSelectionBounds();
    if (bounds.singleMerge) {
      cellNameBox.value = bounds.singleMerge.split(':')[0];
    } else if (bounds.isMulti) {
      cellNameBox.value = `${indexToCol(bounds.minCol)}${bounds.minRow}:${indexToCol(bounds.maxCol)}${bounds.maxRow}`;
    } else {
      cellNameBox.value = selectedCoord;
    }

    const sheet = workbook.sheets[activeSheet];
    const cellObj = sheet?.cells[selectedCoord];

    if (cellObj && cellObj.f) {
      formulaInput.value = cellObj.f;
      cellMetaBadge.style.display = 'inline-block';
      cellMetaBadge.className = 'cell-meta-badge formula';
      cellMetaBadge.textContent = `= ${cellObj.v ?? ''}`;
    } else {
      formulaInput.value = cellEditText(sheet, selectedCoord);
      cellMetaBadge.style.display = 'none';
    }

    highlightSelectedCellInDOM(scroll);
    updateStatusMetrics();
    updateFormatToolbarState();
    if (window.MauriPivot) window.MauriPivot.onSelectionChange(activeSheet, selectedCoord);
    if (window.MauriCorMarks) window.MauriCorMarks.onSelect(activeSheet, selectedCoord);
  }

  const NUM_FMT_LABELS = { general: 'General', number: 'Número', currency: 'Moneda', percent: 'Porcentaje' };

  function updateFormatToolbarState() {
    const sheet = workbook.sheets[activeSheet];
    const s = (sheet && sheet.cells[selectedCoord] && sheet.cells[selectedCoord].s) || {};
    btnBold.classList.toggle('active', !!s.bold);
    btnItalic.classList.toggle('active', !!s.italic);
    btnUnderline.classList.toggle('active', !!s.underline);
    btnStrike.classList.toggle('active', !!s.strike);
    btnWrapText.classList.toggle('active', !!s.wrap);
    btnAlignLeft.classList.toggle('active', s.align === 'left');
    btnAlignCenter.classList.toggle('active', s.align === 'center');
    btnAlignRight.classList.toggle('active', s.align === 'right');
    btnValignTop.classList.toggle('active', s.valign === 'top');
    btnValignMiddle.classList.toggle('active', s.valign === 'middle');
    btnValignBottom.classList.toggle('active', s.valign === 'bottom');
    btnMergeCenter.classList.toggle('active', !!getSelectionBounds().singleMerge);
    fontFamilySelect.value = FONT_FAMILY_WHITELIST.has(s.fontFamily) ? s.fontFamily : 'Calibri';
    fontSizeSelect.value = String(s.fontSize || 11);
    numFmtLabel.textContent = NUM_FMT_LABELS[s.numFmt] || 'General';
  }

  // keepView: whole row/column selections leave the scroll position alone, like Excel
  function selectRange(startCoordStr, endCoordStr, keepView = false) {
    const p1 = parseCoord(startCoordStr);
    const p2 = parseCoord(endCoordStr);
    if (!p1 || !p2) return;
    selectedCoord = p1.coord;
    selectionEndCoord = p2.coord;
    selectCell(p2.coord, true, !keepView);
  }

  // scrollIntoView ignores the sticky column/row headers, so scroll manually.
  function scrollCellIntoView(td) {
    const vp = document.getElementById('spreadsheetViewport');
    const vr = vp.getBoundingClientRect();
    const r = td.getBoundingClientRect();
    const z = zoomFactor();
    const headH = gridHead.getBoundingClientRect().height;
    const rowHeader = gridBody.querySelector('th.row-header');
    const rowHW = rowHeader ? rowHeader.getBoundingClientRect().width : 0;
    const sheet = workbook.sheets[activeSheet];
    let frozenH = 0;
    for (let i = 0; i < view.frozenRows; i++) frozenH += rowHeightPx(sheet, view.visRows[i]);
    let frozenW = 0;
    for (const c of view.visCols) if (c <= view.frozenCols) frozenW += view.colPx[c];
    const top = vr.top + headH + frozenH * z;
    const left = vr.left + rowHW + frozenW * z;
    const bottom = vr.top + vp.clientHeight;
    const right = vr.left + vp.clientWidth;
    const row = Number(td.parentElement && td.parentElement.dataset.row);
    const p = parseCoord(td.dataset.coord || '');
    const inFrozenRow = view.frozenRows && row <= view.visRows[view.frozenRows - 1];
    const inFrozenCol = p && p.col <= view.frozenCols;
    if (!inFrozenRow) {
      if (r.top < top) vp.scrollTop -= top - r.top;
      else if (r.bottom > bottom) vp.scrollTop += Math.min(r.bottom - bottom, r.top - top);
    }
    if (!inFrozenCol) {
      if (r.left < left) vp.scrollLeft -= left - r.left;
      else if (r.right > right) vp.scrollLeft += Math.min(r.right - right, r.left - left);
    }
  }

  // only selection changes (selectCell) scroll; repainting the selection keeps the view
  function ensureColRendered(col) {
    if (!view.colVirtual || !view.colWin || view.colWin.set.has(col) || !view.colIdx.has(col) || col <= view.frozenCols) return;
    const vp = document.getElementById('spreadsheetViewport');
    const z = zoomFactor();
    const nf = view.nFrozenCols;
    const frozenW = nf ? view.colLeft[view.visCols[nf]] - ROW_HEADER_PX : 0;
    vp.scrollLeft = Math.max(0, (view.colLeft[col] - ROW_HEADER_PX - frozenW - 60) * z);
    refreshColWindow();
  }

  // elements carrying selection classes, so repainting the selection doesn't search the whole grid
  const SEL_CLASSES = ['selected-cell', 'in-selection-range', 'sel-edge-top', 'sel-edge-bottom', 'sel-edge-left', 'sel-edge-right', 'copied-range-cell', 'autofill-preview-cell', 'active-col-header', 'active-row-header'];
  let decorated = [];
  function highlightSelectedCellInDOM(scroll = false) {
    if (scroll) {
      const focusP = parseCoord(selectionEndCoord || selectedCoord);
      if (focusP) { ensureRowRendered(focusP.row); ensureColRendered(focusP.col); }
      // measure before changing any class: the layout is still clean, so this costs no reflow
      const focusTd = gridBody.querySelector(`td[data-coord="${selectionEndCoord || selectedCoord}"]`);
      if (focusTd) scrollCellIntoView(focusTd);
    }
    for (const el of decorated) if (el.isConnected) el.classList.remove(...SEL_CLASSES);
    gridBody.querySelectorAll('td.autofill-preview-cell').forEach(el => el.classList.remove('autofill-preview-cell'));
    const prevHandle = gridBody.querySelector('.cell-fill-handle');
    if (prevHandle) prevHandle.remove();
    decorated = [];
    const mark = (el, ...cls) => { el.classList.add(...cls); decorated.push(el); };

    const bounds = getSelectionBounds();
    const { minRow, maxRow, minCol, maxCol } = bounds;

    const anchorTd = gridBody.querySelector(`td[data-coord="${selectedCoord}"]`);
    if (anchorTd) mark(anchorTd, 'selected-cell');

    for (const th of gridHead.querySelectorAll('th[data-col]')) {
      const c = colToIndex(th.dataset.col);
      if (c >= minCol && c <= maxCol) mark(th, 'active-col-header');
    }

    // walk the rendered rows once instead of looking up every selected cell
    const clip = clipboardState && clipboardState.sheetName === activeSheet ? clipboardState : null;
    const colOf = coord => colToIndex(coord.replace(/\d+$/, ''));
    for (const tr of gridBody.rows) {
      const r = Number(tr.dataset.row);
      if (!r) continue;
      const inSel = r >= minRow && r <= maxRow;
      const inClip = clip && r >= clip.minRow && r <= clip.maxRow;
      if (!inSel && !inClip) continue;
      for (const cell of tr.cells) {
        if (cell.tagName === 'TH') { if (inSel) mark(cell, 'active-row-header'); continue; }
        const coord = cell.dataset.coord;
        if (!coord) continue;
        const c = colOf(coord);
        if (inClip && c >= clip.minCol && c <= clip.maxCol) mark(cell, 'copied-range-cell');
        if (!inSel || c < minCol || c > maxCol) continue;
        const cls = ['in-selection-range'];
        if (r === minRow) cls.push('sel-edge-top');
        if (r + (cell.rowSpan || 1) - 1 === maxRow) cls.push('sel-edge-bottom');
        if (c === minCol) cls.push('sel-edge-left');
        if (c + (cell.colSpan || 1) - 1 === maxCol) cls.push('sel-edge-right');
        mark(cell, ...cls);
      }
    }

    const brCoord = `${indexToCol(maxCol)}${maxRow}`;
    const brTd = gridBody.querySelector(`td[data-coord="${brCoord}"]`) || anchorTd;
    if (brTd && !inlineEditor) {
      const handle = document.createElement('div');
      handle.className = 'cell-fill-handle';
      handle.title = 'Drag to auto-fill / copy cells';
      brTd.appendChild(handle);
    }

  }

  // ---- dates typed / shown like Excel (stored as serial numbers)
  const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);
  function parseDateInput(text) {
    let m = /^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm])?)?$/.exec(text);
    let y, mo, d, h = 0, mi = 0, se = 0, ap = null;
    if (m) {
      mo = +m[1]; d = +m[2]; y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
      if (m[4] !== undefined) { h = +m[4]; mi = +m[5]; se = m[6] ? +m[6] : 0; ap = m[7]; }
    } else if ((m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text))) {
      y = +m[1]; mo = +m[2]; d = +m[3];
    } else {
      return null;
    }
    if (ap) { const pm = /p/i.test(ap); if (h === 12) h = pm ? 12 : 0; else if (pm) h += 12; }
    if (mo < 1 || mo > 12 || d < 1 || d > 31 || h > 23 || mi > 59) return null;
    const dt = new Date(Date.UTC(y, mo - 1, d));
    if (dt.getUTCMonth() !== mo - 1) return null;
    const serial = (Date.UTC(y, mo - 1, d) - EXCEL_EPOCH_UTC) / 86400000 + (h * 3600 + mi * 60 + se) / 86400;
    return { serial, hasTime: m[4] !== undefined };
  }

  function cellEditText(sheet, coord) {
    const cellObj = sheet && sheet.cells[coord];
    if (!cellObj) return '';
    if (cellObj.f) return cellObj.f;
    const v = cellObj.v;
    if (v === undefined || v === null) return '';
    const p = parseCoord(coord);
    const st = p ? styleAt(sheet, p.row, p.col) : cellObj.s;
    if (typeof v === 'number' && st && st.nf && window.ExcelNumberFormat.isDateFormat(st.nf)) {
      const fmt = Math.abs(v - Math.floor(v)) > 1e-9 ? 'm/d/yyyy h:mm:ss AM/PM' : 'm/d/yyyy';
      return window.ExcelNumberFormat.formatValue(v, fmt).text;
    }
    return v;
  }

  function applyCellValueRaw(sheetName, coord, rawInput) {
    if (staleView) {
      if (!editsWhileStale.has(sheetName)) editsWhileStale.set(sheetName, new Set());
      editsWhileStale.get(sheetName).add(coord);
    }
    writeCellValue(sheetName, coord, rawInput);
    if (window.MauriCorMarks && window.MauriCorMarks.onUserEdit) window.MauriCorMarks.onUserEdit(sheetName, coord);
  }

  function writeCellValue(sheetName, coord, rawInput) {
    const sheet = workbook.sheets[sheetName];
    if (!sheet) return;
    const trimmed = String(rawInput ?? '').trim();
    const existingStyle = sheet.cells[coord] && sheet.cells[coord].s ? sheet.cells[coord].s : null;

    if (trimmed === '') {
      if (existingStyle) sheet.cells[coord] = { s: existingStyle };
      else delete sheet.cells[coord];
    } else if (trimmed.startsWith('=')) {
      sheet.cells[coord] = existingStyle ? { f: trimmed, v: '', s: existingStyle } : { f: trimmed, v: '' };
    } else {
      let val = trimmed;
      let style = existingStyle;
      const date = parseDateInput(trimmed);
      if (/^-?\d+(\.\d+)?$/.test(trimmed)) {
        val = Number(trimmed);
      } else if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(trimmed)) {
        val = Number(trimmed.replace(/,/g, ''));
      } else if (date) {
        // like Excel: a typed date becomes a date value; give it a date format if it has none
        val = date.serial;
        const p = parseCoord(coord);
        const current = p ? styleAt(sheet, p.row, p.col) : existingStyle;
        if (!(current && current.nf && window.ExcelNumberFormat.isDateFormat(current.nf))) {
          style = { ...(current ? JSON.parse(JSON.stringify(current)) : {}), nf: date.hasTime ? 'm/d/yyyy h:mm' : 'm/d/yyyy' };
          delete style.numFmt;
        }
      }
      sheet.cells[coord] = style ? { v: val, s: style } : { v: val };
    }
  }

  // recalculates only the formulas that depend on cells minRow..maxRow x minCol..maxCol of a sheet
  // (formulaEngine.js recalculateCells); a huge block is cheaper to recalculate whole
  // (returns what engine.recalculateCells returns, for refreshValues)
  function recalcRange(sheetName, minRow, maxRow, minCol, maxCol, more = []) {
    if ((maxRow - minRow + 1) * (maxCol - minCol + 1) > 50000) { engine.recalculateAll(); return null; }
    const changes = more.slice();
    for (let r = minRow; r <= maxRow; r++) {
      for (let c = minCol; c <= maxCol; c++) changes.push([sheetName, `${indexToCol(c)}${r}`]);
    }
    return engine.recalculateCells(changes);
  }

  function setCellContent(sheetName, coord, rawInput) {
    if (lockedEdit([sheetName])) return; // REUNION BLOQUEADA
    { const pc = parseCoord(coord); if (pc && totalProHit(sheetName, [pc.row], [pc.col])) return; } // TOTAL PRO
    const sheet = workbook.sheets[sheetName];
    if (!sheet) return;
    pushUndoCells(sheetName, [coord]);
    applyCellValueRaw(sheetName, coord, rawInput);
    const affected = engine.recalculateCells([[sheetName, coord]]);
    if (sheetName === activeSheet) refreshValues(affected); else renderSheet();
    selectCell(coord, false);
    saveWorkbookState([coord]);
  }

  // rows / columns not on screen (filter, rows in 0, hidden by hand, closed day columns): whatever is done
  // to a selection skips them, like Excel, so nothing that can't be seen gets changed
  function rowShown(r) {
    const sh = workbook && workbook.sheets[activeSheet];
    return !(sh && view.sheetName === activeSheet && view.rowIdx && r <= (sh.maxRow || 0) && !view.rowIdx.has(r));
  }
  function colShown(c) {
    const sh = workbook && workbook.sheets[activeSheet];
    return !(sh && view.sheetName === activeSheet && view.colIdx && c <= (sh.maxCol || 0) && !view.colIdx.has(c));
  }
  function shownRows(a, b) { const out = []; for (let r = a; r <= b; r++) if (rowShown(r)) out.push(r); return out; }
  function shownCols(a, b) { const out = []; for (let c = a; c <= b; c++) if (colShown(c)) out.push(c); return out; }
  // `count` visible rows (or columns) starting at `from`
  function takeShown(from, count, shown) { const out = []; for (let i = from; out.length < count && i < from + count + 100000; i++) if (shown(i)) out.push(i); return out; }

  function clearSelectedRange() {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    if (totalProHitBounds(getSelectionBounds())) return; // TOTAL PRO
    { const b = getSelectionBounds(); if (waitWhileUpdating((b.maxRow - b.minRow + 1) * (b.maxCol - b.minCol + 1))) return; }
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;
    pushUndoState();
    const { minRow, maxRow, minCol, maxCol } = getSelectionBounds();
    for (let r = minRow; r <= maxRow; r++) {
      if (!rowShown(r)) continue;
      for (let c = minCol; c <= maxCol; c++) {
        if (!colShown(c)) continue;
        applyCellValueRaw(activeSheet, `${indexToCol(c)}${r}`, '');
      }
    }
    refreshValues(recalcRange(activeSheet, minRow, maxRow, minCol, maxCol));
    updateStatusMetrics();
    saveWorkbookState();
  }

  // ============================================================================
  // CELL FORMATTING (fill, font, borders, number format, format painter)
  // ============================================================================

  function applyStyleToSelection(mutator, bounds = getSelectionBounds(), withUndo = true) {
    if (lockedEdit([activeSheet], !withUndo)) return; // REUNION BLOQUEADA
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;
    if (withUndo) pushUndoState();
    const { minRow, maxRow, minCol, maxCol } = bounds;
    for (let r = minRow; r <= maxRow; r++) {
      if (!rowShown(r)) continue;
      for (let c = minCol; c <= maxCol; c++) {
        if (!colShown(c)) continue;
        const coord = `${indexToCol(c)}${r}`;
        if (!sheet.cells[coord]) sheet.cells[coord] = {};
        if (!sheet.cells[coord].s) sheet.cells[coord].s = baseStyle(sheet);
        mutator(sheet.cells[coord].s);
        if (Object.keys(sheet.cells[coord].s).length === 0) delete sheet.cells[coord].s;
        if (Object.keys(sheet.cells[coord]).length === 0) delete sheet.cells[coord];
      }
    }
    renderSheet();
    highlightSelectedCellInDOM();
    updateFormatToolbarState();
    saveWorkbookState();
  }

  function toggleBoldSelection() {
    const sheet = workbook.sheets[activeSheet];
    const anchorStyle = sheet && sheet.cells[selectedCoord] && sheet.cells[selectedCoord].s;
    const turnOn = !(anchorStyle && anchorStyle.bold);
    applyStyleToSelection(s => { if (turnOn) s.bold = true; else delete s.bold; });
  }

  function toggleItalicSelection() {
    const sheet = workbook.sheets[activeSheet];
    const anchorStyle = sheet && sheet.cells[selectedCoord] && sheet.cells[selectedCoord].s;
    const turnOn = !(anchorStyle && anchorStyle.italic);
    applyStyleToSelection(s => { if (turnOn) s.italic = true; else delete s.italic; });
  }

  function toggleUnderlineSelection() {
    const sheet = workbook.sheets[activeSheet];
    const anchorStyle = sheet && sheet.cells[selectedCoord] && sheet.cells[selectedCoord].s;
    const turnOn = !(anchorStyle && anchorStyle.underline);
    applyStyleToSelection(s => { if (turnOn) s.underline = true; else delete s.underline; });
  }

  function toggleStrikeSelection() {
    const sheet = workbook.sheets[activeSheet];
    const anchorStyle = sheet && sheet.cells[selectedCoord] && sheet.cells[selectedCoord].s;
    const turnOn = !(anchorStyle && anchorStyle.strike);
    applyStyleToSelection(s => { if (turnOn) s.strike = true; else delete s.strike; });
  }

  function toggleWrapSelection() {
    const sheet = workbook.sheets[activeSheet];
    const anchorStyle = sheet && sheet.cells[selectedCoord] && sheet.cells[selectedCoord].s;
    const turnOn = !(anchorStyle && anchorStyle.wrap);
    applyStyleToSelection(s => { if (turnOn) s.wrap = true; else delete s.wrap; });
  }

  function setAlignSelection(align) {
    applyStyleToSelection(s => { s.align = align; });
  }

  function setValignSelection(valign) {
    applyStyleToSelection(s => { s.valign = valign; });
  }

  function setFontFamilySelection(family) {
    applyStyleToSelection(s => { s.fontFamily = family; });
  }

  function setFontSizeSelection(size) {
    applyStyleToSelection(s => { s.fontSize = size; });
  }

  function growShrinkFontSelection(delta) {
    const sheet = workbook.sheets[activeSheet];
    const anchorStyle = sheet && sheet.cells[selectedCoord] && sheet.cells[selectedCoord].s;
    const current = (anchorStyle && anchorStyle.fontSize) || 11;
    const next = Math.max(6, Math.min(72, current + delta));
    applyStyleToSelection(s => { s.fontSize = next; });
  }

  function setQuickNumFmtSelection(numFmt) {
    applyStyleToSelection(s => { delete s.nf; s.numFmt = numFmt; });
  }

  function adjustDecimalsSelection(delta) {
    applyStyleToSelection(s => {
      delete s.nf;
      if (!s.numFmt || s.numFmt === 'general') s.numFmt = 'number';
      const current = typeof s.decimals === 'number' ? s.decimals : 2;
      s.decimals = Math.max(0, Math.min(10, current + delta));
    });
  }

  function mergeRangeOverlaps(mergeStr, minRow, maxRow, minCol, maxCol) {
    const parts = mergeStr.split(':');
    const p1 = parseCoord(parts[0]);
    const p2 = parseCoord(parts[1]);
    if (!p1 || !p2) return false;
    const mMinRow = Math.min(p1.row, p2.row), mMaxRow = Math.max(p1.row, p2.row);
    const mMinCol = Math.min(p1.col, p2.col), mMaxCol = Math.max(p1.col, p2.col);
    return !(mMaxRow < minRow || mMinRow > maxRow || mMaxCol < minCol || mMinCol > maxCol);
  }

  function toggleMergeCenterSelection() {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    if (waitWhileUpdating()) return;
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;
    sheet.merges = sheet.merges || [];
    const bounds = getSelectionBounds();
    const { minRow, maxRow, minCol, maxCol } = bounds;
    const anchorCoord = `${indexToCol(minCol)}${minRow}`;

    if (!bounds.isMulti) return; // a single plain cell: nothing to merge

    pushUndoState();

    const hasMergeInside = sheet.merges.some(m => mergeRangeOverlaps(m, minRow, maxRow, minCol, maxCol));
    if (hasMergeInside) {
      // Excel: when the selection contains merged cells, the button unmerges them
      sheet.merges = sheet.merges.filter(m => !mergeRangeOverlaps(m, minRow, maxRow, minCol, maxCol));
    } else {
      sheet.merges = sheet.merges.filter(m => !mergeRangeOverlaps(m, minRow, maxRow, minCol, maxCol));
      sheet.merges.push(`${anchorCoord}:${indexToCol(maxCol)}${maxRow}`);
      if (!sheet.cells[anchorCoord]) sheet.cells[anchorCoord] = {};
      if (!sheet.cells[anchorCoord].s) sheet.cells[anchorCoord].s = baseStyle(sheet);
      sheet.cells[anchorCoord].s.align = 'center';
      sheet.cells[anchorCoord].s.valign = 'middle';
      for (let r = minRow; r <= maxRow; r++) {
        for (let c = minCol; c <= maxCol; c++) {
          const coord = `${indexToCol(c)}${r}`;
          if (coord === anchorCoord) continue;
          applyCellValueRaw(activeSheet, coord, '');
        }
      }
    }

    engine.recalculateAll();
    renderSheet();
    selectCell(anchorCoord, false);
    saveWorkbookState();
  }

  function applyBorderPreset(preset) {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;
    pushUndoState();
    const { minRow, maxRow, minCol, maxCol } = getSelectionBounds();
    for (let r = minRow; r <= maxRow; r++) {
      if (!rowShown(r)) continue;
      for (let c = minCol; c <= maxCol; c++) {
        if (!colShown(c)) continue;
        const coord = `${indexToCol(c)}${r}`;
        if (preset === 'none') {
          const cellObj = sheet.cells[coord];
          if (cellObj && cellObj.s) {
            delete cellObj.s.border;
            if (Object.keys(cellObj.s).length === 0) delete cellObj.s;
            if (Object.keys(cellObj).length === 0) delete sheet.cells[coord];
          }
          continue;
        }
        if (!sheet.cells[coord]) sheet.cells[coord] = {};
        if (!sheet.cells[coord].s) sheet.cells[coord].s = baseStyle(sheet);
        const style = sheet.cells[coord].s;
        const border = style.border || {};
        if (preset === 'all') {
          border.top = border.right = border.bottom = border.left = true;
        } else if (preset === 'outer') {
          if (r === minRow) border.top = true;
          if (r === maxRow) border.bottom = true;
          if (c === minCol) border.left = true;
          if (c === maxCol) border.right = true;
        } else if (preset === 'bottom') {
          if (r === maxRow) border.bottom = true;
        }
        style.border = border;
      }
    }
    if (preset === 'none') {
      const clearSide = (coord, side) => {
        const cellObj = sheet.cells[coord];
        if (!cellObj || !cellObj.s || !cellObj.s.border) return;
        delete cellObj.s.border[side];
        if (Object.keys(cellObj.s.border).length === 0) delete cellObj.s.border;
        if (Object.keys(cellObj.s).length === 0) delete cellObj.s;
        if (Object.keys(cellObj).length === 0) delete sheet.cells[coord];
      };
      for (let c = minCol; c <= maxCol; c++) {
        if (minRow > 1) clearSide(`${indexToCol(c)}${minRow - 1}`, 'bottom');
        clearSide(`${indexToCol(c)}${maxRow + 1}`, 'top');
      }
      for (let r = minRow; r <= maxRow; r++) {
        if (minCol > 1) clearSide(`${indexToCol(minCol - 1)}${r}`, 'right');
        clearSide(`${indexToCol(maxCol + 1)}${r}`, 'left');
      }
    }
    renderSheet();
    highlightSelectedCellInDOM();
    saveWorkbookState();
  }

  function clearFormatSelection() {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;
    pushUndoState();
    const { minRow, maxRow, minCol, maxCol } = getSelectionBounds();
    for (let r = minRow; r <= maxRow; r++) {
      if (!rowShown(r)) continue;
      for (let c = minCol; c <= maxCol; c++) {
        if (!colShown(c)) continue;
        const coord = `${indexToCol(c)}${r}`;
        const cellObj = sheet.cells[coord];
        if (cellObj && cellObj.s) {
          delete cellObj.s;
          if (Object.keys(cellObj).length === 0) delete sheet.cells[coord];
        }
      }
    }
    renderSheet();
    highlightSelectedCellInDOM();
    updateFormatToolbarState();
    saveWorkbookState();
    showToast('Formatting cleared');
  }

  function startFormatPainter() {
    const sheet = workbook.sheets[activeSheet];
    const src = sheet && sheet.cells[selectedCoord] && sheet.cells[selectedCoord].s;
    formatPainterSource = src ? JSON.parse(JSON.stringify(src)) : {};
    formatPainterActive = true;
    gridBody.classList.add('format-painter-active');
    btnFormatPainter.classList.add('active');
    showToast('Format Painter: select the cell(s) to paint');
  }

  function stopFormatPainter() {
    formatPainterActive = false;
    formatPainterSource = null;
    gridBody.classList.remove('format-painter-active');
    btnFormatPainter.classList.remove('active');
  }

  function applyFormatPainterToSelection() {
    if (lockedEdit()) { stopFormatPainter(); return; } // REUNION BLOQUEADA
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) { stopFormatPainter(); return; }
    pushUndoState();
    const { minRow, maxRow, minCol, maxCol } = getSelectionBounds();
    const hasStyle = Object.keys(formatPainterSource || {}).length > 0;
    for (let r = minRow; r <= maxRow; r++) {
      if (!rowShown(r)) continue;
      for (let c = minCol; c <= maxCol; c++) {
        if (!colShown(c)) continue;
        const coord = `${indexToCol(c)}${r}`;
        if (!sheet.cells[coord]) sheet.cells[coord] = {};
        if (hasStyle) {
          sheet.cells[coord].s = JSON.parse(JSON.stringify(formatPainterSource));
        } else {
          delete sheet.cells[coord].s;
        }
        if (Object.keys(sheet.cells[coord]).length === 0) delete sheet.cells[coord];
      }
    }
    stopFormatPainter();
    renderSheet();
    highlightSelectedCellInDOM();
    updateFormatToolbarState();
    saveWorkbookState();
    showToast('Format applied');
  }

  // Shift relative references of a formula by (dRow, dCol); `$` parts stay fixed (Excel semantics).
  const SHIFT_REF_RE = /(?<![A-Za-z0-9_.$])((?:'[^']+'|[A-Za-z_][\w.]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w(])/g;
  function shiftFormula(formula, dRow, dCol) {
    if (!formula || (dRow === 0 && dCol === 0)) return formula;
    return formula.split(/("[^"]*")/).map(part => {
      if (part.startsWith('"')) return part;
      return part.replace(SHIFT_REF_RE, (m, sheetPrefix, colAbs, col, rowAbs, row) => {
        const newCol = colAbs ? colToIndex(col.toUpperCase()) : colToIndex(col.toUpperCase()) + dCol;
        const newRow = rowAbs ? Number(row) : Number(row) + dRow;
        if (newCol < 1 || newRow < 1) return '#REF!';
        return `${sheetPrefix || ''}${colAbs}${indexToCol(newCol)}${rowAbs}${newRow}`;
      });
    }).join('');
  }

  function copyCellWithFormat(sheet, srcR, srcC, destR, destC) {
    const src = sheet.cells[`${indexToCol(srcC)}${srcR}`];
    const destCoord = `${indexToCol(destC)}${destR}`;
    if (!src) { delete sheet.cells[destCoord]; return; }
    const copy = JSON.parse(JSON.stringify(src));
    delete copy.pv; // copied from a pivot table: now the user's own cell
    if (copy.f) {
      copy.f = shiftFormula(copy.f, destR - srcR, destC - srcC);
      copy.v = '';
    }
    sheet.cells[destCoord] = copy;
  }

  function cellDisplayText(cellObj) {
    if (!cellObj || cellObj.v === undefined || cellObj.v === null) return '';
    return String(cellObj.s && cellObj.s.numFmt ? formatCellDisplay(cellObj.v, cellObj.s) : cellObj.v);
  }

  function copySelection(isCut = false) {
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;
    if (isCut && lockedEdit()) isCut = false; // REUNION BLOQUEADA: cut becomes copy
    if (isCut && totalProHitBounds(getSelectionBounds())) isCut = false; // TOTAL PRO: cut becomes copy
    const { minRow, maxRow, minCol, maxCol } = getSelectionBounds();
    const grid = [];
    const tsvRows = [];
    // only what is on screen (Excel copies the visible cells of a filtered range)
    const rows = shownRows(minRow, maxRow);
    const cols = shownCols(minCol, maxCol);
    if (!rows.length || !cols.length) return;

    for (const r of rows) {
      const rowCells = [];
      const rowText = [];
      for (const c of cols) {
        const cellObj = sheet.cells[`${indexToCol(c)}${r}`];
        const copied = cellObj ? JSON.parse(JSON.stringify(cellObj)) : null;
        if (copied) delete copied.pv; // pasted from a pivot table: now the user's own cell
        rowCells.push(copied);
        rowText.push(cellDisplayText(cellObj));
      }
      grid.push(rowCells);
      tsvRows.push(rowText.join('\t'));
    }

    const merges = (sheet.merges || [])
      .map(m => m.split(':').map(parseCoord))
      .filter(([a, b]) => a && b && rows.includes(a.row) && rows.includes(b.row) && cols.includes(a.col) && cols.includes(b.col)
        && rows.indexOf(b.row) - rows.indexOf(a.row) === b.row - a.row && cols.indexOf(b.col) - cols.indexOf(a.col) === b.col - a.col)
      .map(([a, b]) => ({ r1: rows.indexOf(a.row), c1: cols.indexOf(a.col), r2: rows.indexOf(b.row), c2: cols.indexOf(b.col) }));

    const tsv = tsvRows.join('\r\n');
    clipboardState = {
      sheetName: activeSheet,
      minRow,
      maxRow,
      minCol,
      maxCol,
      rows,
      cols,
      isCut,
      grid,
      merges,
      tsv
    };

    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(tsv).catch(() => {});
    }

    highlightSelectedCellInDOM();
    const count = rows.length * cols.length;
    showToast(`${isCut ? 'Cut' : 'Copied'}: ${count} cell(s) (${indexToCol(minCol)}${minRow}:${indexToCol(maxCol)}${maxRow})`);
  }

  function normalizeClipboardText(txt) {
    return String(txt || '').replace(/\r\n?/g, '\n').replace(/\n$/, '');
  }

  function pasteFromClipboard() {
    if (!(navigator.clipboard && navigator.clipboard.readText)) {
      if (clipboardState) pasteInternalClipboard();
      return;
    }
    const timeout = new Promise((_, reject) => setTimeout(() => reject(new Error('timeout')), 1500));
    Promise.race([navigator.clipboard.readText(), timeout]).then(txt => {
      if (clipboardState && (!txt || normalizeClipboardText(txt) === normalizeClipboardText(clipboardState.tsv))) {
        pasteInternalClipboard();
      } else if (txt) {
        const rows = normalizeClipboardText(txt).split('\n');
        pasteDataMatrix(rows.map(line => line.split('\t')));
      } else if (clipboardState) {
        pasteInternalClipboard();
      }
    }).catch(() => {
      if (clipboardState) pasteInternalClipboard();
    });
  }

  // Excel-style paste: full cells (value, formula, format, merges), relative formula shift, tiling.
  function pasteInternalClipboard() {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    if (waitWhileUpdating()) return;
    const clip = clipboardState;
    const sheet = workbook.sheets[activeSheet];
    if (!clip || !sheet) return;
    const srcSheet = workbook.sheets[clip.sheetName];

    pushUndoState([activeSheet, clip.sheetName]);
    markSheetDirty(clip.sheetName);
    const bounds = getSelectionBounds();
    const srcRows = clip.grid.length;
    const srcCols = clip.grid[0].length;
    const clipRows = clip.rows || Array.from({ length: srcRows }, (_, i) => clip.minRow + i);
    const clipCols = clip.cols || Array.from({ length: srcCols }, (_, i) => clip.minCol + i);
    // destination: only rows / columns on screen
    const selR = shownRows(bounds.minRow, bounds.maxRow);
    const selC = shownCols(bounds.minCol, bounds.maxCol);
    const tile = selR.length && selC.length && selR.length % srcRows === 0 && selC.length % srcCols === 0;
    const destRows = tile ? selR : takeShown(bounds.minRow, srcRows, rowShown);
    const destCols = tile ? selC : takeShown(bounds.minCol, srcCols, colShown);
    if (totalProHit(activeSheet, destRows, destCols)) return; // TOTAL PRO
    const targetRows = destRows.length;
    const targetCols = destCols.length;
    const endR = destRows[targetRows - 1];
    const endC = destCols[targetCols - 1];

    // Cut: empty the source first (it may overlap the destination)
    if (clip.isCut && srcSheet) {
      for (const r of clipRows) {
        for (const c of clipCols) delete srcSheet.cells[`${indexToCol(c)}${r}`];
      }
      srcSheet.merges = (srcSheet.merges || []).filter(m => !mergeRangeOverlaps(m, clip.minRow, clip.maxRow, clip.minCol, clip.maxCol));
    }

    sheet.merges = (sheet.merges || []).filter(m => !mergeRangeOverlaps(m, bounds.minRow, endR, bounds.minCol, endC));

    for (let dr = 0; dr < targetRows; dr++) {
      for (let dc = 0; dc < targetCols; dc++) {
        const destR = destRows[dr];
        const destC = destCols[dc];
        const destCoord = `${indexToCol(destC)}${destR}`;
        const src = clip.grid[dr % srcRows][dc % srcCols];
        if (!src) { delete sheet.cells[destCoord]; continue; }
        const copy = JSON.parse(JSON.stringify(src));
        if (copy.f && !clip.isCut) {
          const srcR = clipRows[dr % srcRows];
          const srcC = clipCols[dc % srcCols];
          copy.f = shiftFormula(copy.f, destR - srcR, destC - srcC);
          copy.v = '';
        }
        sheet.cells[destCoord] = copy;
      }
    }

    for (let tr = 0; tr < targetRows; tr += srcRows) {
      for (let tc = 0; tc < targetCols; tc += srcCols) {
        for (const m of clip.merges || []) {
          const r1 = destRows[tr + m.r1], c1 = destCols[tc + m.c1], r2 = destRows[tr + m.r2], c2 = destCols[tc + m.c2];
          if (r1 === undefined || r2 === undefined || c1 === undefined || c2 === undefined || r2 - r1 !== m.r2 - m.r1 || c2 - c1 !== m.c2 - m.c1) continue;
          sheet.merges.push(`${indexToCol(c1)}${r1}:${indexToCol(c2)}${r2}`);
        }
      }
    }

    const cutCells = [];
    if (clip.isCut && srcSheet) {
      for (const r of clipRows) {
        for (const c of clipCols) cutCells.push([clip.sheetName, `${indexToCol(c)}${r}`]);
      }
    }
    if (clip.isCut) clipboardState = null;
    if (endR + 5 > sheet.maxRow) sheet.maxRow = endR + 20;
    if (endC + 2 > sheet.maxCol) sheet.maxCol = endC + 5;

    refreshValues(recalcRange(activeSheet, bounds.minRow, endR, bounds.minCol, endC, cutCells));
    selectedCoord = `${indexToCol(bounds.minCol)}${bounds.minRow}`;
    selectionEndCoord = `${indexToCol(endC)}${endR}`;
    selectCell(selectionEndCoord, true, false); // Excel keeps the view after pasting
    saveWorkbookState();
  }

  // Plain text paste from outside the app: values only, destination formatting is kept.
  function pasteDataMatrix(matrix) {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    if (!matrix || matrix.length === 0) return;
    if (waitWhileUpdating(matrix.length * Math.max(...matrix.map(r => r.length)))) return;
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;

    pushUndoState();
    const bounds = getSelectionBounds();
    const srcRows = matrix.length;
    const srcCols = matrix[0].length;
    const selRows = bounds.maxRow - bounds.minRow + 1;
    const selCols = bounds.maxCol - bounds.minCol + 1;

    // one value over a selection fills its visible cells; a block goes into visible rows / columns
    const fill = srcRows === 1 && srcCols === 1 && (selRows > 1 || selCols > 1);
    const destRows = fill ? shownRows(bounds.minRow, bounds.maxRow) : takeShown(bounds.minRow, srcRows, rowShown);
    const destCols = fill ? shownCols(bounds.minCol, bounds.maxCol) : takeShown(bounds.minCol, srcCols, colShown);
    if (!destRows.length || !destCols.length) return;
    if (totalProHit(activeSheet, destRows, destCols)) return; // TOTAL PRO
    const targetRows = destRows.length;
    const targetCols = destCols.length;

    for (let dr = 0; dr < targetRows; dr++) {
      for (let dc = 0; dc < targetCols; dc++) {
        const destR = destRows[dr];
        const destC = destCols[dc];
        const destCoord = `${indexToCol(destC)}${destR}`;
        applyCellValueRaw(activeSheet, destCoord, matrix[dr % srcRows][dc % srcCols]);
      }
    }

    const endR = destRows[targetRows - 1];
    const endC = destCols[targetCols - 1];
    if (endR + 5 > sheet.maxRow) sheet.maxRow = endR + 20;
    if (endC + 2 > sheet.maxCol) sheet.maxCol = endC + 5;

    refreshValues(recalcRange(activeSheet, bounds.minRow, endR, bounds.minCol, endC));
    selectedCoord = `${indexToCol(bounds.minCol)}${bounds.minRow}`;
    selectionEndCoord = `${indexToCol(endC)}${endR}`;
    highlightSelectedCellInDOM();
    updateStatusMetrics();
    saveWorkbookState();
  }

  function fillSelectionDown() {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    if (totalProHitBounds(getSelectionBounds())) return; // TOTAL PRO
    if (waitWhileUpdating()) return;
    const { minRow, maxRow, minCol, maxCol } = getSelectionBounds();
    if (maxRow <= minRow) return;
    const sheet = workbook.sheets[activeSheet];
    pushUndoState();
    for (let c = minCol; c <= maxCol; c++) {
      if (!colShown(c)) continue;
      for (let r = minRow + 1; r <= maxRow; r++) if (rowShown(r)) copyCellWithFormat(sheet, minRow, c, r, c);
    }
    refreshValues(recalcRange(activeSheet, minRow + 1, maxRow, minCol, maxCol));
    updateStatusMetrics();
    saveWorkbookState();
    showToast('Filled down (Ctrl+D)');
  }

  function fillSelectionRight() {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    if (totalProHitBounds(getSelectionBounds())) return; // TOTAL PRO
    if (waitWhileUpdating()) return;
    const { minRow, maxRow, minCol, maxCol } = getSelectionBounds();
    if (maxCol <= minCol) return;
    const sheet = workbook.sheets[activeSheet];
    pushUndoState();
    for (let r = minRow; r <= maxRow; r++) {
      if (!rowShown(r)) continue;
      for (let c = minCol + 1; c <= maxCol; c++) if (colShown(c)) copyCellWithFormat(sheet, r, minCol, r, c);
    }
    refreshValues(recalcRange(activeSheet, minRow, maxRow, minCol + 1, maxCol));
    updateStatusMetrics();
    saveWorkbookState();
    showToast('Filled right (Ctrl+R)');
  }

  // Inline Editor inside Cell
  // Formula reference picking (click/drag cells while typing a formula)
  let refPick = null; // { input, start, end, anchor, focus, dragging }

  function getFormulaEditingInput() {
    if (inlineEditor && document.activeElement === inlineEditor.input) return inlineEditor.input;
    if (document.activeElement === formulaInput) return formulaInput;
    return null;
  }

  function canInsertReference(input) {
    if (!input || !input.value.startsWith('=')) return false;
    if (refPick && refPick.input === input && input.selectionStart === refPick.end) return true;
    const before = input.value.slice(0, input.selectionStart).trimEnd();
    return /[=(,;+\-*/^&<>:]$/.test(before);
  }

  function writePickedReference() {
    if (!refPick) return;
    const p1 = parseCoord(refPick.anchor);
    const p2 = parseCoord(refPick.focus);
    if (!p1 || !p2) return;
    const a = `${indexToCol(Math.min(p1.col, p2.col))}${Math.min(p1.row, p2.row)}`;
    const b = `${indexToCol(Math.max(p1.col, p2.col))}${Math.max(p1.row, p2.row)}`;
    const ref = a === b ? a : `${a}:${b}`;
    const input = refPick.input;
    input.value = input.value.slice(0, refPick.start) + ref + input.value.slice(refPick.end);
    refPick.end = refPick.start + ref.length;
    input.setSelectionRange(refPick.end, refPick.end);
    if (input !== formulaInput) formulaInput.value = input.value;
    else if (inlineEditor) inlineEditor.input.value = input.value;
    updateFormulaRefHighlight(input.value);
    highlightPickedReference(p1, p2);
  }

  function highlightPickedReference(p1, p2) {
    gridBody.querySelectorAll('td.ref-pick-cell').forEach(el => el.classList.remove('ref-pick-cell'));
    if (!p1 || !p2) return;
    for (let r = Math.min(p1.row, p2.row); r <= Math.max(p1.row, p2.row); r++) {
      for (let c = Math.min(p1.col, p2.col); c <= Math.max(p1.col, p2.col); c++) {
        const td = gridBody.querySelector(`td[data-coord="${indexToCol(c)}${r}"]`);
        if (td) td.classList.add('ref-pick-cell');
      }
    }
  }

  function endReferencePick() {
    refPick = null;
    highlightPickedReference(null, null);
  }

  // Excel-style colored outlines around every range referenced by the formula being edited
  const FORMULA_REF_COLORS = ['#1f6fd1', '#d13438', '#8e44ad', '#107c41', '#ca5010', '#00838f', '#c2185b'];
  const FORMULA_REF_RE = /(?<![A-Za-z0-9_$.])(?:(?:'([^']+)'|([A-Za-z_][\w.]*))!)?\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?(?![\w(])/g;

  function clearFormulaRefHighlight() {
    gridBody.querySelectorAll('td.formula-ref-cell').forEach(td => {
      td.classList.remove('formula-ref-cell');
      ['--ref-color', '--ref-bt', '--ref-br', '--ref-bb', '--ref-bl'].forEach(p => td.style.removeProperty(p));
    });
  }

  function updateFormulaRefHighlight(text) {
    clearFormulaRefHighlight();
    if (!text || !text.startsWith('=')) return;
    const withoutStrings = text.replace(/"[^"]*"/g, m => ' '.repeat(m.length));
    let colorIdx = 0;
    for (const m of withoutStrings.matchAll(FORMULA_REF_RE)) {
      const sheetName = m[1] || m[2];
      if (sheetName && sheetName !== activeSheet) continue;
      const p1 = parseCoord(`${m[3].toUpperCase()}${m[4]}`);
      const p2 = m[5] ? parseCoord(`${m[5].toUpperCase()}${m[6]}`) : p1;
      if (!p1 || !p2) continue;
      const color = FORMULA_REF_COLORS[colorIdx++ % FORMULA_REF_COLORS.length];
      const minR = Math.min(p1.row, p2.row), maxR = Math.max(p1.row, p2.row);
      const minC = Math.min(p1.col, p2.col), maxC = Math.max(p1.col, p2.col);
      for (let r = minR; r <= maxR; r++) {
        for (let c = minC; c <= maxC; c++) {
          const td = gridBody.querySelector(`td[data-coord="${indexToCol(c)}${r}"]`);
          if (!td) continue;
          td.classList.add('formula-ref-cell');
          td.style.setProperty('--ref-color', color);
          td.style.setProperty('--ref-bt', r === minR ? '2px' : '0');
          td.style.setProperty('--ref-bb', r === maxR ? '2px' : '0');
          td.style.setProperty('--ref-bl', c === minC ? '2px' : '0');
          td.style.setProperty('--ref-br', c === maxC ? '2px' : '0');
        }
      }
    }
  }

  function startInlineEdit(coord, initialText = null) {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    { const pc = parseCoord(coord); if (pc && totalProHit(activeSheet, [pc.row], [pc.col])) return; } // TOTAL PRO
    const td = gridBody.querySelector(`td[data-coord="${coord}"]`);
    if (!td) return;
    closeInlineEditor(false);

    const sheet = workbook.sheets[activeSheet];
    const cellObj = sheet?.cells[coord];
    const startVal = initialText !== null ? initialText : cellEditText(sheet, coord);

    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'cell-inline-editor';
    input.value = startVal;

    td.appendChild(input);
    input.focus();
    if (initialText === null) input.select();
    else input.setSelectionRange(input.value.length, input.value.length);

    inlineEditor = { coord, input };
    updateFormulaRefHighlight(input.value);

    input.addEventListener('input', () => {
      formulaInput.value = input.value;
      updateFormulaRefHighlight(input.value);
    });

    input.addEventListener('keydown', (e) => {
      e.stopPropagation();

      if (e.key === 'ArrowDown' || e.key === 'ArrowUp' || e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
        e.preventDefault();
        const val = input.value;
        closeInlineEditor(false);
        setCellContent(activeSheet, coord, val);
        if (e.key === 'ArrowDown') moveSelection(1, 0);
        else if (e.key === 'ArrowUp') moveSelection(-1, 0);
        else if (e.key === 'ArrowRight') moveSelection(0, 1);
        else if (e.key === 'ArrowLeft') moveSelection(0, -1);
        return;
      }

      if (e.key === 'Enter' || e.key === 'Tab') {
        e.preventDefault();
        const val = input.value;
        closeInlineEditor(false);
        setCellContent(activeSheet, coord, val);
        if (e.key === 'Enter') moveSelection(1, 0);
        else moveSelection(0, e.shiftKey ? -1 : 1);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        closeInlineEditor(false);
        selectCell(coord, false);
      }
    });

    input.addEventListener('blur', () => {
      setTimeout(() => {
        if (inlineEditor && inlineEditor.coord === coord) {
          const val = input.value;
          closeInlineEditor(false);
          setCellContent(activeSheet, coord, val);
        }
      }, 120);
    });
  }

  function closeInlineEditor(commit = false) {
    endReferencePick();
    clearFormulaRefHighlight();
    if (!inlineEditor) return;
    const { coord, input } = inlineEditor;
    const val = input.value;
    inlineEditor = null;
    if (input.parentNode) input.parentNode.removeChild(input);
    if (commit) setCellContent(activeSheet, coord, val);
  }

  // holding an arrow key repeats faster than the screen paints: the selection moves at once,
  // the grid is repainted once per frame with wherever it ended up
  let movePaint = null;
  function moveSelection(dRow, dCol, extendSelection = false, coalesce = false) {
    const baseCoord = extendSelection ? (selectionEndCoord || selectedCoord) : selectedCoord;
    const parsed = parseCoord(baseCoord);
    if (!parsed) return;
    const sheet = workbook.sheets[activeSheet];
    let needsRender = false;

    // Step out of a merged block from its edge, like Excel
    const m = findMergeAt(parsed.coord);
    let fromRow = parsed.row, fromCol = parsed.col;
    if (m) {
      if (dRow > 0) fromRow = m.r2; else if (dRow < 0) fromRow = m.r1;
      if (dCol > 0) fromCol = m.c2; else if (dCol < 0) fromCol = m.c1;
    }
    const targetRow = Math.max(1, fromRow + dRow);
    let targetCol = Math.max(1, fromCol + dCol);
    // move along the columns as displayed (skips hidden ones, follows expanded day columns)
    const visIdx = dCol ? view.visCols.indexOf(fromCol) : -1;
    if (visIdx >= 0 && view.visCols[visIdx + dCol] !== undefined) targetCol = view.visCols[visIdx + dCol];
    else if (visIdx >= 0 && dCol < 0) targetCol = fromCol;

    if (targetRow > (sheet.maxRow || 100)) {
      sheet.maxRow = targetRow + 25;
      needsRender = true;
    }
    if (targetCol > (sheet.maxCol || 20)) {
      sheet.maxCol = targetCol + 5;
      needsRender = true;
    }

    if (needsRender) renderSheet();
    const target = `${indexToCol(targetCol)}${targetRow}`;
    if (!coalesce) { selectCell(target, extendSelection); return; }
    if (extendSelection) selectionEndCoord = target;
    else selectedCoord = selectionEndCoord = target;
    if (movePaint) return;
    const paint = () => {
      if (!movePaint) return;
      cancelAnimationFrame(movePaint.raf);
      clearTimeout(movePaint.timer);
      movePaint = null;
      selectCell(extendSelection ? selectionEndCoord : selectedCoord, extendSelection);
    };
    movePaint = { raf: requestAnimationFrame(paint), timer: setTimeout(paint, 50) }; // timer: frames paused
  }

  // Row / Column Insert & Delete
  // ---- Excel-like row insert / delete: every reference to the moved rows follows them
  //   op = { sheet, at, n } inserts n rows before `at`; op = { sheet, d1, d2 } deletes rows d1..d2.
  //   Applies to the formulas of every sheet (unqualified refs of the same sheet, or Sheet!refs),
  //   and to the sheet's merges, row heights, hidden rows, filters, conditional-format ranges, pivots and tables.
  const RANGE_REF_RE = /(?<![A-Za-z0-9_.$!])((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?(\$?[A-Za-z]{1,3}\$?)(\d+)(?::(\$?[A-Za-z]{1,3}\$?)(\d+))?(?![\w(])/g;
  const unquoteSheet = prefix => {
    const n = prefix.slice(0, -1);
    return n.startsWith("'") ? n.slice(1, -1).replace(/''/g, "'") : n;
  };
  function mapRowRange(r1, r2, op) {
    if (op.n) return [r1 >= op.at ? r1 + op.n : r1, r2 >= op.at ? r2 + op.n : r2];
    const n = op.d2 - op.d1 + 1;
    if (r1 >= op.d1 && r2 <= op.d2) return null; // the whole range was deleted
    const a = r1 < op.d1 ? r1 : (r1 > op.d2 ? r1 - n : op.d1);
    const b = r2 < op.d1 ? r2 : (r2 > op.d2 ? r2 - n : op.d1 - 1);
    return [a, b];
  }
  function adjustRowRefs(text, homeSheet, op) {
    if (!text) return text;
    return String(text).split(/("[^"]*")/).map(part => {
      if (part.startsWith('"')) return part;
      return part.replace(RANGE_REF_RE, (m, prefix, c1, r1, c2, r2) => {
        const target = prefix ? unquoteSheet(prefix) : homeSheet;
        if (target !== op.sheet) return m;
        if (c2 === undefined) {
          const res = mapRowRange(Number(r1), Number(r1), op);
          return res ? `${prefix || ''}${c1}${res[0]}` : '#REF!';
        }
        const res = mapRowRange(Number(r1), Number(r2), op);
        return res ? `${prefix || ''}${c1}${res[0]}:${c2}${res[1]}` : '#REF!';
      });
    }).join('');
  }
  // sheets whose formulas mention `sheetName` (for the undo snapshot)
  function sheetsReferencing(sheetName) {
    const names = new Set([sheetName]);
    for (const [name, sh] of Object.entries(workbook.sheets)) {
      if (names.has(name)) continue;
      for (const cell of Object.values(sh.cells || {})) {
        if (cell.f && cell.f.includes(sheetName)) { names.add(name); break; }
      }
    }
    return [...names];
  }
  function applyRowOp(op) {
    // 1) formulas everywhere (by their old positions)
    for (const [name, sh] of Object.entries(workbook.sheets)) {
      let changed = false;
      for (const cell of Object.values(sh.cells || {})) {
        if (!cell.f) continue;
        const f = adjustRowRefs(cell.f, name, op);
        if (f !== cell.f) { cell.f = f; changed = true; }
      }
      if (changed) markSheetDirty(name);
    }
    const sheet = workbook.sheets[op.sheet];
    const mapRow = r => { const res = mapRowRange(r, r, op); return res ? res[0] : null; };
    // 2) structures of the sheet itself
    const adjustList = list => (list || []).map(ref => adjustRowRefs(ref, op.sheet, op)).filter(ref => ref && !ref.includes('#REF!'));
    if (sheet.merges) sheet.merges = adjustList(sheet.merges);
    if (sheet.filters) sheet.filters.forEach(f => { if (f.ref) f.ref = adjustRowRefs(f.ref, op.sheet, op); });
    if (sheet.condFormats) {
      sheet.condFormats.forEach(cf => { cf.ranges = adjustList(cf.ranges); });
      sheet.condFormats = sheet.condFormats.filter(cf => cf.ranges.length);
    }
    for (const key of ['hiddenRows', 'filterHiddenRows']) {
      if (sheet[key]) sheet[key] = sheet[key].map(mapRow).filter(r => r !== null);
    }
    if (sheet.rowHeights) {
      const h = {};
      for (const [r, v] of Object.entries(sheet.rowHeights)) { const nr = mapRow(Number(r)); if (nr !== null) h[nr] = v; }
      sheet.rowHeights = h;
    }
    if (sheet.styleBounds) {
      const b = sheet.styleBounds.rows;
      sheet.styleBounds.rows = op.n ? (b >= op.at ? b + op.n : b) : (b > op.d2 ? b - (op.d2 - op.d1 + 1) : Math.min(b, op.d1 - 1));
    }
    for (const t of Object.values(workbook.tables || {})) if (t.sheet === op.sheet && t.ref) t.ref = adjustRowRefs(t.ref, op.sheet, op);
    for (const pv of workbook.pivots || []) {
      if (pv.source && pv.source.sheet === op.sheet && pv.source.ref) pv.source.ref = adjustRowRefs(pv.source.ref, op.sheet, op);
      if (pv.sheet === op.sheet) for (const k of ['location', 'area', 'anchor']) if (pv[k]) pv[k] = adjustRowRefs(pv[k], op.sheet, op);
    }
  }

  function insertRowsAt(insertRow, count = 1) {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    if (waitWhileUpdating()) return;
    const sheet = workbook.sheets[activeSheet];
    if (!sheet || count < 1) return;
    pushUndoState(sheetsReferencing(activeSheet));
    applyRowOp({ sheet: activeSheet, at: insertRow, n: count });

    const maxR = Math.max(sheet.maxRow || 100, getLastRealRow(activeSheet) + 5);
    for (let r = maxR; r >= insertRow; r--) {
      for (let c = 1; c <= (sheet.maxCol || 20); c++) {
        const colStr = indexToCol(c);
        const srcCell = sheet.cells[`${colStr}${r}`];
        if (srcCell) {
          sheet.cells[`${colStr}${r + count}`] = JSON.parse(JSON.stringify(srcCell));
          delete sheet.cells[`${colStr}${r}`];
        } else {
          delete sheet.cells[`${colStr}${r + count}`];
        }
      }
    }

    sheet.maxRow = Math.max(sheet.maxRow || 100, maxR + count + 20);
    // Plan de cosecha: the new rows get TOTAL PRO and DIF (row 4 titles) like the row above (or below), with format
    const tp = totalProCols(activeSheet);
    if (tp && insertRow >= 5) {
      const cols = [...tp];
      for (let c = 1; c <= (sheet.maxCol || 60); c++) {
        if (/^DIF$/i.test(String((sheet.cells[`${indexToCol(c)}4`] || {}).v ?? '').trim())) cols.push(c);
      }
      for (const c of cols) {
        const col = indexToCol(c);
        const tplRow = [insertRow - 1, insertRow + count].find(r => r >= 5 && sheet.cells[`${col}${r}`] && sheet.cells[`${col}${r}`].f
          && !new RegExp(`SUM\\(\\$?${col}\\$?\\d+:`, 'i').test(sheet.cells[`${col}${r}`].f)); // not the column total
        if (!tplRow) continue;
        const tpl = sheet.cells[`${col}${tplRow}`];
        for (let r = insertRow; r < insertRow + count; r++) {
          const cell = { f: shiftFormula(tpl.f, r - tplRow, 0) };
          if (tpl.s) cell.s = JSON.parse(JSON.stringify(tpl.s));
          sheet.cells[`${col}${r}`] = cell;
        }
      }
    }
    recalcSoon();
    renderSheet();
    selectCell(`A${insertRow}`, false, false); // keep the view where it is
    saveWorkbookState();
    showToast(`${count} row(s) inserted at row ${insertRow}`);
  }

  function deleteSelectedRows() {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    if (waitWhileUpdating()) return;
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;
    const { minRow, maxRow } = getSelectionBounds();
    // only the rows on screen: rows hidden by a filter / by hand inside the selection stay
    const rows = shownRows(minRow, maxRow);
    if (!rows.length) return;
    const count = rows.length;
    const runs = [];
    for (const r of rows) {
      const last = runs[runs.length - 1];
      if (last && last[1] === r - 1) last[1] = r; else runs.push([r, r]);
    }

    pushUndoState(sheetsReferencing(activeSheet));
    for (const [d1, d2] of runs.reverse()) { // bottom first: the rows above keep their numbers
      const n = d2 - d1 + 1;
      applyRowOp({ sheet: activeSheet, d1, d2 });
      const maxR = Math.max(sheet.maxRow || 100, getLastRealRow(activeSheet) + 5);
      for (let r = d1; r <= maxR; r++) {
        for (let c = 1; c <= (sheet.maxCol || 20); c++) {
          const colStr = indexToCol(c);
          const srcCell = sheet.cells[`${colStr}${r + n}`];
          if (srcCell) {
            sheet.cells[`${colStr}${r}`] = JSON.parse(JSON.stringify(srcCell));
          } else {
            delete sheet.cells[`${colStr}${r}`];
          }
        }
      }
    }

    recalcSoon();
    renderSheet();
    selectCell(`A${minRow}`, false, false);
    saveWorkbookState();
    showToast(`${count} row(s) deleted`);
  }

  function expandGridDimensions(extraRows = 0, extraCols = 0) {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;
    if (extraRows > 0) sheet.maxRow = (sheet.maxRow || 100) + extraRows;
    if (extraCols > 0) sheet.maxCol = (sheet.maxCol || 20) + extraCols;
    renderSheet();
    saveWorkbookState();
    showToast(
      extraRows > 0
        ? `Added ${extraRows} more rows at the bottom (Total: ${sheet.maxRow} rows)`
        : `Added ${extraCols} more columns to the right (Up to column ${indexToCol(sheet.maxCol)})`
    );
  }

  // Fill Handle Preview & Commit
  function updateFillHandlePreview(hoverCoord) {
    gridBody.querySelectorAll('td.autofill-preview-cell').forEach(el => el.classList.remove('autofill-preview-cell'));
    const pHover = parseCoord(hoverCoord);
    if (!pHover) return;
    fillPreviewTargetCoord = hoverCoord;

    const bounds = getSelectionBounds();
    const minR = Math.min(bounds.minRow, pHover.row);
    const maxR = Math.max(bounds.maxRow, pHover.row);
    const minC = Math.min(bounds.minCol, pHover.col);
    const maxC = Math.max(bounds.maxCol, pHover.col);

    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        if (r >= bounds.minRow && r <= bounds.maxRow && c >= bounds.minCol && c <= bounds.maxCol) continue;
        const td = gridBody.querySelector(`td[data-coord="${indexToCol(c)}${r}"]`);
        if (td) td.classList.add('autofill-preview-cell');
      }
    }
  }

  function commitFillHandleDrag() {
    if (lockedEdit()) return; // REUNION BLOQUEADA
    if (waitWhileUpdating()) return;
    if (!fillPreviewTargetCoord) return;
    const pHover = parseCoord(fillPreviewTargetCoord);
    fillPreviewTargetCoord = null;
    if (!pHover) return;

    const bounds = getSelectionBounds();
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return;

    const srcRows = bounds.maxRow - bounds.minRow + 1;
    const srcCols = bounds.maxCol - bounds.minCol + 1;

    const minR = Math.min(bounds.minRow, pHover.row);
    const maxR = Math.max(bounds.maxRow, pHover.row);
    const minC = Math.min(bounds.minCol, pHover.col);
    const maxC = Math.max(bounds.maxCol, pHover.col);
    if (totalProHit(activeSheet, spanOf(minR, maxR), spanOf(minC, maxC))) return; // TOTAL PRO

    if (minR === bounds.minRow && maxR === bounds.maxRow && minC === bounds.minCol && maxC === bounds.maxCol) {
      return;
    }

    pushUndoState();
    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        if (r >= bounds.minRow && r <= bounds.maxRow && c >= bounds.minCol && c <= bounds.maxCol) continue;
        if (!rowShown(r) || !colShown(c)) continue;
        const sr = bounds.minRow + ((r - bounds.minRow) % srcRows + srcRows) % srcRows;
        const sc = bounds.minCol + ((c - bounds.minCol) % srcCols + srcCols) % srcCols;
        copyCellWithFormat(sheet, sr, sc, r, c);
      }
    }

    refreshValues(recalcRange(activeSheet, minR, maxR, minC, maxC));
    selectedCoord = `${indexToCol(minC)}${minR}`;
    selectionEndCoord = `${indexToCol(maxC)}${maxR}`;
    highlightSelectedCellInDOM();
    updateStatusMetrics();
    saveWorkbookState();
    showToast(`Auto-fill applied (${indexToCol(minC)}${minR}:${indexToCol(maxC)}${maxR})`);
  }

  // each sheet (of each book) keeps its own scroll and selected cell while the page is open:
  // going back to a sheet returns where it was left; a sheet not visited yet starts at A1, at the top
  const sheetViews = new Map(); // "book|sheet" -> { top, left, coord }
  const lastSheetOf = new Map(); // book -> the sheet it was on when this page left it
  const sheetViewKey = (key, name) => `${key}|${name}`;
  function rememberSheetView() {
    const vp = document.getElementById('spreadsheetViewport');
    if (!vp || !workbook || !workbook.sheets[activeSheet]) return;
    sheetViews.set(sheetViewKey(WB_KEY, activeSheet), { top: vp.scrollTop, left: vp.scrollLeft, coord: selectedCoord });
    lastSheetOf.set(WB_KEY, activeSheet);
  }
  // back to a book left in this page: the sheet it was on, where it was
  function returnToBookView() {
    const back = lastSheetOf.get(WB_KEY);
    const sh = back && workbook.sheets[back];
    if (sh && !sh.hidden && back !== activeSheet && !progressiveSheets.has(progressiveSheetId(WB_KEY, back))) {
      activeSheet = back;
      renderSheetTabs();
      renderSheet();
      sheetTabsList.querySelector('.sheet-tab.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
    restoreSheetView();
  }
  function restoreSheetView() {
    const vp = document.getElementById('spreadsheetViewport');
    const saved = sheetViews.get(sheetViewKey(WB_KEY, activeSheet));
    selectCell(saved && parseCoord(saved.coord) ? saved.coord : 'A1', false, false);
    if (!vp) return;
    vp.scrollTop = saved ? saved.top : 0;
    vp.scrollLeft = saved ? saved.left : 0;
  }

  function switchSheet(sheetName) {
    if (!workbook.sheets[sheetName]) return;
    if (progressiveSheets.has(progressiveSheetId(WB_KEY, sheetName))) {
      showToast('Espera unos segundos: esta hoja todavía se está cargando', true);
      return;
    }
    if (sheetName !== activeSheet) rememberSheetView();
    activeSheet = sheetName;
    renderSheetTabs();
    renderSheet();
    restoreSheetView();
    sheetTabsList.querySelector('.sheet-tab.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }

  let workspaceSwitchPromise = null;
  async function switchWorkbookApartado(key, updateHistory = true) {
    if (!VALID_WB_KEYS.includes(key) || key === WB_KEY) return;
    if (workspaceSwitchPromise) return workspaceSwitchPromise;

    workspaceSwitchPromise = (async () => {
      const previousKey = WB_KEY;
      rememberSheetView(); // where the book being left was, to come back to it
      await flushPendingSave();
      // the book being left keeps its engine and is followed in the background from now on
      if (workbook && engine) workbookEngineCache.set(previousKey, engine);
      trackedBooks.add(previousKey);
      clearTimeout(actualizarDataPollTimer);
      clearTimeout(actualizarInventarioPollTimer);
      actualizarDataPollTimer = null;
      actualizarInventarioPollTimer = null;
      closeInlineEditor(true);

      let nextWorkbook = workbookCache.get(key);
      const fromMemory = !!nextWorkbook;
      let fromBrowser = false;
      if (!nextWorkbook && !workbookLoading.has(key)) {
        const saved = await cachedBook(key); // the copy this browser kept from an earlier visit
        if (saved) {
          try {
            nextWorkbook = await saved.clone().json();
            fromBrowser = true;
            const rev = saved.headers.get('X-Book-Rev');
            if (rev && copyFresh(saved)) bookRevs.set(key, rev); else bookRevs.delete(key);
          } catch (e) { nextWorkbook = null; }
        }
      }
      if (!nextWorkbook) nextWorkbook = await prefetchWorkbook(key);
      if (!nextWorkbook) {
        setWorkbookKey(previousKey);
        showToast(`No se pudo cargar ${key}.`, true);
        return;
      }

      undoStack.length = 0;
      redoStack.length = 0;
      dirtySheets.clear();
      // "updating" belonged to the book being left (it may still be loading in the background): the
      // book being opened sets its own below if it needs it
      setStale(false);
      editsWhileStale.clear();
      activateWorkbook(nextWorkbook, key);
      returnToBookView();
      updateUndoRedoButtons();
      if (updateHistory) history.pushState({ wb: key }, '', `/?wb=${key}`);
      // followed without gaps since it was left: already up to date, nothing to download
      if (fromBrowser || (fromMemory && (staleBooks.has(key) || !trackedBooks.has(key)))) revalidateCurrentBook();
      staleBooks.delete(key);
      trackedBooks.delete(key);
      if (WB_KEY === 'reunion') {
        pollActualizarData();
        pollActualizarInventario();
      }
    })().finally(() => { workspaceSwitchPromise = null; });

    return workspaceSwitchPromise;
  }

  function bindWorkspaceNavigation() {
    document.querySelectorAll('.wb-switch [data-wb]').forEach(link => {
      link.addEventListener('mouseenter', () => prefetchWorkbook(link.dataset.wb));
      link.addEventListener('focus', () => prefetchWorkbook(link.dataset.wb));
      link.addEventListener('pointerdown', () => prefetchWorkbook(link.dataset.wb));
      link.addEventListener('click', event => {
        event.preventDefault();
        switchWorkbookApartado(link.dataset.wb);
      });
    });
    window.addEventListener('popstate', () => switchWorkbookApartado(wbFromUrl(), false));
  }

  function addNewSheet() {
    if (waitWhileUpdating()) return;
    pushUndoState();
    let idx = (workbook.sheetOrder?.length || 1) + 1;
    let newName = `Sheet${idx}`;
    while (workbook.sheets[newName]) {
      idx++;
      newName = `Sheet${idx}`;
    }
    workbook.sheets[newName] = {
      maxRow: 100,
      maxCol: 20,
      colWidths: {},
      merges: [],
      cells: {}
    };
    workbook.sheetOrder.push(newName);
    switchSheet(newName);
    saveWorkbookState();
    showToast(`New sheet "${newName}" created`);
  }

  function renameSheet(oldName) {
    if (lockedEdit([oldName])) return; // REUNION BLOQUEADA
    if (waitWhileUpdating()) return;
    const nextName = prompt('New sheet name:', oldName);
    if (!nextName) return;
    const trimmed = nextName.trim();
    if (!trimmed || trimmed === oldName) return;
    if (workbook.sheets[trimmed]) {
      showToast('A sheet with that name already exists', true);
      return;
    }
    // like Excel, formulas that point at the old name are updated
    const esc = oldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const refRe = new RegExp(`(^|[^A-Za-z0-9_.'])(?:'${esc.replace(/'/g, "''")}'|${esc})!`, 'g');
    const needsQuotes = !/^[A-Za-z_][A-Za-z0-9_.]*$/.test(trimmed);
    const newRef = needsQuotes ? `'${trimmed.replace(/'/g, "''")}'!` : `${trimmed}!`;
    const touched = Object.keys(workbook.sheets).filter(n => Object.values(workbook.sheets[n].cells || {}).some(c => c && c.f && refRe.test(c.f) && ((refRe.lastIndex = 0) || true)));
    pushUndoState([oldName, ...touched]);
    for (const n of touched) {
      for (const cell of Object.values(workbook.sheets[n].cells)) {
        if (cell && cell.f) { refRe.lastIndex = 0; cell.f = cell.f.replace(refRe, (m, pre) => `${pre}${newRef}`); }
      }
      markSheetDirty(n);
    }
    for (const t of Object.values(workbook.tables || {})) if (t.sheet === oldName) t.sheet = trimmed;
    if (window.MauriPivot) window.MauriPivot.onSheetRenamed(oldName, trimmed);
    workbook.sheets[trimmed] = workbook.sheets[oldName];
    delete workbook.sheets[oldName];
    const idx = workbook.sheetOrder.indexOf(oldName);
    if (idx !== -1) workbook.sheetOrder[idx] = trimmed;
    if (activeSheet === oldName) activeSheet = trimmed;
    markSheetDirty(oldName);
    markSheetDirty(trimmed);
    // "P Cosecha YYWW": title and week columns follow the new name (weeks.js)
    if (window.MauriWeeks) window.MauriWeeks.onSheetRenamed(oldName, trimmed);
    recalcSoon();
    renderSheetTabs();
    renderSheet();
    updateStatusMetrics();
    saveWorkbookState();
    showToast(`Sheet renamed to "${trimmed}"`);
  }

  function deleteSheet(sheetName) {
    if (lockedEdit([sheetName])) return; // REUNION BLOQUEADA
    if (waitWhileUpdating()) return;
    const order = workbook.sheetOrder || Object.keys(workbook.sheets);
    if (visibleSheets().length <= 1 && !workbook.sheets[sheetName]?.hidden) {
      showToast('A workbook must contain at least one visible worksheet', true);
      return;
    }
    if (!workbook.sheets[sheetName]) return;

    const confirmed = confirm(`⚠️ Are you sure you want to permanently delete sheet "${sheetName}"?`);
    if (!confirmed) return;

    pushUndoState([sheetName]);
    markSheetDirty(sheetName);
    const idx = order.indexOf(sheetName);
    delete workbook.sheets[sheetName];
    if (window.MauriPivot) window.MauriPivot.onSheetDeleted(sheetName);
    workbook.sheetOrder = order.filter(n => n !== sheetName);

    if (activeSheet === sheetName) {
      const vis = visibleSheets();
      activeSheet = vis[Math.min(Math.max(0, idx), vis.length - 1)] || vis[0];
    }

    recalcSoon();
    renderSheetTabs();
    renderSheet();
    selectCell('A1', false);
    saveWorkbookState();
    showToast(`Sheet "${sheetName}" deleted (Ctrl+Z to undo)`);
  }

  function duplicateSheet(sheetName) {
    if (waitWhileUpdating()) return;
    const src = workbook.sheets[sheetName];
    if (!src) return;
    pushUndoState();
    let copyIdx = 2;
    let newName = `${sheetName} (${copyIdx})`;
    while (workbook.sheets[newName]) {
      copyIdx++;
      newName = `${sheetName} (${copyIdx})`;
    }
    workbook.sheets[newName] = JSON.parse(JSON.stringify(src));
    const idx = workbook.sheetOrder.indexOf(sheetName);
    if (idx !== -1) {
      workbook.sheetOrder.splice(idx + 1, 0, newName);
    } else {
      workbook.sheetOrder.push(newName);
    }
    switchSheet(newName);
    saveWorkbookState();
    showToast(`Sheet "${sheetName}" duplicated as "${newName}"`);
  }

  // the status bar (count / average / sum) is computed once things settle, not on every drag step
  let statusTimer = null;
  function updateStatusMetrics() {
    clearTimeout(statusTimer);
    statusTimer = setTimeout(computeStatusMetrics, 60);
  }
  function computeStatusMetrics() {
    const bounds = getSelectionBounds();
    const sheet = workbook.sheets[activeSheet];
    let nonEmptyCount = 0;
    let numericCount = 0;
    let numericSum = 0;

    // like Excel's status bar, only visible cells count (filtered / hidden rows and columns are skipped)
    const hiddenR = view.sheetName === activeSheet && view.hiddenRows ? view.hiddenRows : new Set();
    const hiddenC = view.sheetName === activeSheet && view.hiddenCols ? view.hiddenCols : new Set();
    for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
      if (hiddenR.has(r)) continue;
      for (let c = bounds.minCol; c <= bounds.maxCol; c++) {
        if (hiddenC.has(indexToCol(c))) continue;
        const val = sheet?.cells[`${indexToCol(c)}${r}`]?.v;
        if (val !== undefined && val !== null && String(val).trim() !== '') {
          nonEmptyCount++;
          const num = Number(val);
          if (!isNaN(num)) {
            numericCount++;
            numericSum += num;
          }
        }
      }
    }

    if (bounds.isMulti) {
      const rangeStr = `${indexToCol(bounds.minCol)}${bounds.minRow}:${indexToCol(bounds.maxCol)}${bounds.maxRow}`;
      document.getElementById('metricCount').textContent = `Range: ${activeSheet}!${rangeStr} (Count: ${nonEmptyCount})`;
    } else {
      document.getElementById('metricCount').textContent = `Cell: ${activeSheet}!${selectedCoord}`;
    }

    const avg = numericCount > 0 ? numericSum / numericCount : 0;
    document.getElementById('metricAvg').textContent = `Average: ${avg.toLocaleString('en-US', { maximumFractionDigits: 2 })}`;
    document.getElementById('metricSum').textContent = `Sum: ${numericSum.toLocaleString('en-US', { maximumFractionDigits: 2 })}`;
  }

  // opts.sticky: stays until "Cerrar" is clicked (errors of the POSCO buttons); opts.ms: how long it stays
  // ---- Opciones > Revisar > Sin cajas: PegarData orders whose "Caja" column is empty (Temp rows left out).
  // Read only: the list is built each time the panel opens, so after Actualizar Data it is current.
  function sinCajasOrders() {
    const sheet = workbook && workbook.sheets && workbook.sheets.PegarData;
    if (!sheet) return null;
    const cells = sheet.cells || {};
    const val = (coord) => { const c = cells[coord]; return c && c.v != null ? c.v : ''; };
    const col = {};
    const maxCol = sheet.maxCol || 30;
    for (let i = 1; i <= maxCol; i++) {
      const name = String(val(indexToCol(i) + '1')).trim().toLowerCase();
      if (name && !(name in col)) col[name] = indexToCol(i);
    }
    const C = { cliente: col['cust name'], no: col['no.'], flor: col['flor'], caja: col['caja'], load: col['load date'], prod: col['fecha produccion'] };
    if (!C.caja || !C.no) return [];
    const byOrder = new Map();
    for (let r = 2; r <= (sheet.maxRow || 0); r++) {
      const flor = String(val(C.flor + r)).trim();
      if (!flor && !String(val(C.no + r)).trim()) continue;
      if (flor.toLowerCase() === 'temp') continue;
      if (String(val(C.caja + r)).trim()) continue;
      const cliente = String(val(C.cliente + r)).trim();
      const no = String(val(C.no + r)).trim();
      const key = cliente + '\u0001' + no;
      if (!byOrder.has(key)) byOrder.set(key, { cliente, no, load: val(C.load + r), prod: val(C.prod + r), row: r, col: C.no });
    }
    const serial = (v) => { const n = Number(v); return Number.isFinite(n) && n > 0 ? n : Infinity; };
    return [...byOrder.values()].sort((a, b) => serial(a.load) - serial(b.load) || a.cliente.localeCompare(b.cliente) || a.no.localeCompare(b.no));
  }
  function sinCajasDate(v) {
    const n = Number(v);
    if (v === '' || !Number.isFinite(n) || n < 1) return String(v || '');
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000);
    const p = (x) => String(x).padStart(2, '0');
    return `${p(d.getUTCDate())}/${p(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`;
  }
  function openSinCajasPanel() {
    if (progressiveSheets.has(progressiveSheetId(WB_KEY, 'PegarData'))) {
      showToast('Espera unos segundos: PegarData todavía se está cargando', true);
      return;
    }
    const list = sinCajasOrders();
    if (!list) { showToast('Esta página no tiene PegarData', true); return; }
    document.querySelector('.sc-overlay')?.remove();
    const COLS = ['Cliente', 'No.', 'Load Date', 'Fecha Producción'];
    // text shown per column, and the value used to sort it (dates sort by their serial)
    const text = (o) => [o.cliente, o.no, sinCajasDate(o.load), sinCajasDate(o.prod)];
    const sortKey = (o, k) => k === 2 ? Number(o.load) || 0 : k === 3 ? Number(o.prod) || 0 : text(o)[k];
    const filters = [null, null, null, null]; // per column: Set of allowed texts, or null = all
    let order = list.map((o, i) => i);
    let menu = null;

    const ov = document.createElement('div');
    ov.className = 'sc-overlay';
    ov.innerHTML = `<div class="sc-dialog" role="dialog" aria-label="Órdenes sin caja">
      <div class="sc-head"><span class="sc-title">Órdenes sin caja</span>
        <button class="sc-copy" type="button">Copiar</button>
        <button class="sc-close" type="button" title="Cerrar (Esc)">×</button></div>
      <div class="sc-body">${list.length ? `<table class="sc-table"><thead><tr>${COLS.map((n, k) => `<th><span>${n}</span><button type="button" class="sc-af-btn" data-k="${k}" title="Filtro">▾</button></th>`).join('')}</tr></thead><tbody></tbody></table>`
        : '<div class="sc-empty">Todas las órdenes de PegarData tienen caja.</div>'}</div>
      <div class="sc-foot">Columna Caja vacía en PegarData (sin las filas Temp). Pica un renglón para ir a esa orden.</div>
    </div>`;
    const tbody = ov.querySelector('tbody');
    const passes = (o, skip = -1) => text(o).every((t, k) => k === skip || !filters[k] || filters[k].has(t));
    const shown = () => order.map(i => list[i]).filter(o => passes(o));
    const draw = () => {
      if (!tbody) return;
      tbody.innerHTML = order.filter(i => passes(list[i])).map(i => {
        const t = text(list[i]);
        return `<tr data-i="${i}" title="Ir a la fila ${list[i].row} de PegarData">${t.map(x => `<td>${escapeHtml(x)}</td>`).join('')}</tr>`;
      }).join('');
      ov.querySelectorAll('.sc-af-btn').forEach(b => {
        const on = !!filters[Number(b.dataset.k)];
        b.classList.toggle('active', on);
        b.textContent = on ? '⏷' : '▾';
      });
    };
    const closeMenu = () => { if (menu) { menu.remove(); menu = null; } };
    const openMenu = (btn) => {
      const k = Number(btn.dataset.k);
      if (menu && menu.dataset.k === String(k)) { closeMenu(); return; }
      closeMenu();
      // values left by the other columns' filters (like Excel)
      const vals = [];
      const seen = new Set();
      [...list].sort((a, b) => { const x = sortKey(a, k), y = sortKey(b, k); return typeof x === 'number' ? x - y : String(x).localeCompare(String(y), 'es', { numeric: true }); })
        .forEach(o => { if (!passes(o, k)) return; const t = text(o)[k]; if (!seen.has(t)) { seen.add(t); vals.push(t); } });
      const cur = filters[k];
      menu = document.createElement('div');
      menu.className = 'af-menu sc-af-menu no-print';
      menu.dataset.k = String(k);
      menu.innerHTML = `
        <button type="button" class="af-action" data-act="asc">↑ Ordenar de A a Z</button>
        <button type="button" class="af-action" data-act="desc">↓ Ordenar de Z a A</button>
        <div class="af-sep"></div>
        <button type="button" class="af-action" data-act="clear" ${cur ? '' : 'disabled'}>✕ Borrar filtro de "${escapeHtml(COLS[k])}"</button>
        <div class="af-sep"></div>
        <input type="search" class="af-search" placeholder="Buscar" autocomplete="off" />
        <div class="af-list">
          <label class="af-item af-all"><input type="checkbox" data-all /> (Seleccionar todo)</label>
          ${vals.map((t, i) => `<label class="af-item" data-text="${escapeHtml(t.toLowerCase())}"><input type="checkbox" data-v="${i}" ${!cur || cur.has(t) ? 'checked' : ''} /> ${escapeHtml(t || '(Vacías)')}</label>`).join('')}
        </div>
        <div class="af-footer">
          <button type="button" class="af-ok" data-act="ok">Aceptar</button>
          <button type="button" class="af-cancel" data-act="cancel">Cancelar</button>
        </div>`;
      document.body.appendChild(menu);
      const r = btn.getBoundingClientRect();
      menu.style.left = `${Math.max(8, Math.min(window.innerWidth - 268, r.left))}px`;
      menu.style.top = `${Math.max(8, Math.min(window.innerHeight - 430, r.bottom + 2))}px`;
      const boxes = () => [...menu.querySelectorAll('[data-v]')];
      const visible = () => boxes().filter(b => b.closest('.af-item').style.display !== 'none');
      const allBox = menu.querySelector('[data-all]');
      const syncAll = () => {
        const v = visible();
        allBox.checked = v.length > 0 && v.every(b => b.checked);
        allBox.indeterminate = !allBox.checked && v.some(b => b.checked);
      };
      syncAll();
      allBox.addEventListener('change', () => { visible().forEach(b => { b.checked = allBox.checked; }); syncAll(); });
      menu.querySelector('.af-list').addEventListener('change', (e) => { if (!e.target.matches('[data-all]')) syncAll(); });
      const search = menu.querySelector('.af-search');
      search.addEventListener('keydown', (e) => {
        if (e.key === 'Escape') return;
        e.stopPropagation();
        if (e.key === 'Enter') { e.preventDefault(); menu.querySelector('[data-act="ok"]').click(); }
      });
      search.addEventListener('input', () => {
        const q = search.value.trim().toLowerCase();
        boxes().forEach(b => {
          const item = b.closest('.af-item');
          const hit = !q || item.dataset.text.includes(q);
          item.style.display = hit ? '' : 'none';
          if (q) b.checked = hit; // like Excel: searching checks only what matches
        });
        syncAll();
      });
      menu.addEventListener('click', (e) => {
        const act = e.target.closest('[data-act]')?.dataset.act;
        if (!act) return;
        if (act === 'asc' || act === 'desc') {
          const dir = act === 'asc' ? 1 : -1;
          order = [...order].sort((a, b) => {
            const x = sortKey(list[a], k), y = sortKey(list[b], k);
            return dir * (typeof x === 'number' ? x - y : String(x).localeCompare(String(y), 'es', { numeric: true }));
          });
        } else if (act === 'clear') {
          filters[k] = null;
        } else if (act === 'ok') {
          const checked = boxes().filter(b => b.checked).map(b => vals[Number(b.dataset.v)]);
          filters[k] = checked.length === vals.length ? null : new Set(checked);
        }
        closeMenu();
        draw();
      });
      search.focus();
    };

    const close = () => { closeMenu(); ov.remove(); window.removeEventListener('keydown', onKey, true); window.removeEventListener('mousedown', onDown, true); };
    const onKey = (e) => {
      if (e.key !== 'Escape') return;
      e.stopPropagation(); e.preventDefault();
      if (menu) closeMenu(); else close();
    };
    const onDown = (e) => {
      if (menu && !menu.contains(e.target) && !e.target.closest('.sc-af-btn')) closeMenu();
    };
    window.addEventListener('keydown', onKey, true);
    window.addEventListener('mousedown', onDown, true);
    ov.addEventListener('mousedown', (e) => { if (e.target === ov) close(); });
    ov.querySelector('.sc-close').addEventListener('click', close);
    ov.querySelectorAll('.sc-af-btn').forEach(b => b.addEventListener('click', (e) => { e.stopPropagation(); openMenu(b); }));
    ov.querySelector('.sc-copy').addEventListener('click', async () => {
      const txt = [COLS.join('\t'), ...shown().map(o => text(o).join('\t'))].join('\n');
      try { await navigator.clipboard.writeText(txt); }
      catch (e) {
        const ta = document.createElement('textarea'); ta.value = txt; document.body.appendChild(ta); ta.select();
        try { document.execCommand('copy'); } catch (e2) { /* nothing */ } ta.remove();
      }
      showToast('Lista copiada: pégala en Excel o en un correo');
    });
    tbody?.addEventListener('click', (e) => {
      const tr = e.target.closest('tr[data-i]');
      if (!tr) return;
      const o = list[Number(tr.dataset.i)];
      close();
      if (activeSheet !== 'PegarData') switchSheet('PegarData');
      if (activeSheet === 'PegarData') selectCell(o.col + o.row, false);
    });
    draw();
    document.body.appendChild(ov);
  }

  function showToast(msg, isWarn = false, opts = {}) {
    const container = document.getElementById('toastContainer');
    const el = document.createElement('div');
    el.className = `excel-toast${isWarn ? ' warn' : ''}${opts.sticky ? ' sticky' : ''}`;
    el.innerHTML = `<span>${escapeHtml(msg)}</span>`;
    if (opts.sticky) {
      const close = document.createElement('button');
      close.type = 'button';
      close.className = 'toast-close';
      close.textContent = 'Cerrar';
      close.addEventListener('click', () => el.remove());
      el.appendChild(close);
    }
    container.appendChild(el);
    if (!opts.sticky) setTimeout(() => {
      if (el.parentNode) el.remove();
    }, opts.ms || 3800);
  }

  function exportActiveSheetCsv() {
    const sheet = workbook.sheets[activeSheet];
    const lastR = getLastRealRow(activeSheet);
    const maxC = sheet.maxCol || 20;
    const lines = [];
    for (let r = 1; r <= lastR; r++) {
      const rowVals = [];
      for (let c = 1; c <= maxC; c++) {
        const coord = `${indexToCol(c)}${r}`;
        const v = sheet.cells[coord]?.v ?? '';
        rowVals.push(`"${String(v).replace(/"/g, '""')}"`);
      }
      lines.push(rowVals.join(','));
    }
    const blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `${activeSheet}_FormatoMauri.csv`;
    a.click();
    showToast(`Sheet "${activeSheet}" exported to CSV`);
  }

  // Ribbon collapse (Excel's "^" / Ctrl+F1); remembered per browser
  function setRibbonCollapsed(collapsed) {
    document.body.classList.toggle('ribbon-collapsed', collapsed);
    const btn = document.getElementById('btnToggleRibbon');
    if (btn) {
      btn.classList.toggle('checked', collapsed);
      btn.querySelector('.chk').textContent = collapsed ? '✓' : '';
    }
    try { localStorage.setItem('reunion123_ribbon_collapsed', collapsed ? '1' : '0'); } catch (e) { /* ignore */ }
    // the grid area changed size: refresh the rendered rows
    if (activeSheet && workbook) onViewportScroll();
  }

  // "☰" list of every visible sheet (workbooks with many tabs)
  let sheetListMenu = null;
  function closeSheetList() { if (sheetListMenu) { sheetListMenu.remove(); sheetListMenu = null; } }
  function openSheetList(anchor) {
    closeSheetList();
    sheetListMenu = document.createElement('div');
    sheetListMenu.className = 'sheet-list-menu no-print';
    const names = visibleSheets();
    sheetListMenu.innerHTML = `<input type="search" placeholder="Buscar hoja (${names.length})" autocomplete="off" />
      <div class="sheet-list-items">${names.map(n => `<button type="button" data-sheet="${escapeHtml(n)}"${n === activeSheet ? ' class="active"' : ''}>${escapeHtml(n)}</button>`).join('')}</div>`;
    document.body.appendChild(sheetListMenu);
    const r = anchor.getBoundingClientRect();
    sheetListMenu.style.left = `${Math.max(8, r.left)}px`;
    sheetListMenu.style.bottom = `${Math.max(8, window.innerHeight - r.top + 4)}px`;
    const input = sheetListMenu.querySelector('input');
    input.addEventListener('input', () => {
      const q = input.value.trim().toLowerCase();
      sheetListMenu.querySelectorAll('.sheet-list-items button').forEach(b => {
        b.style.display = !q || b.dataset.sheet.toLowerCase().includes(q) ? '' : 'none';
      });
    });
    input.addEventListener('keydown', e => {
      if (e.key === 'Escape') closeSheetList();
      if (e.key === 'Enter') {
        const first = [...sheetListMenu.querySelectorAll('.sheet-list-items button')].find(b => b.style.display !== 'none');
        if (first) { switchSheet(first.dataset.sheet); closeSheetList(); }
      }
    });
    sheetListMenu.addEventListener('click', e => {
      const b = e.target.closest('[data-sheet]');
      if (!b) return;
      switchSheet(b.dataset.sheet);
      closeSheetList();
    });
    sheetListMenu.querySelector('.active')?.scrollIntoView({ block: 'center' });
    setTimeout(() => input.focus(), 0);
  }

  function bindEvents() {
    document.getElementById('btnSheetList').addEventListener('click', (e) => {
      if (sheetListMenu) closeSheetList(); else openSheetList(e.currentTarget);
    });
    window.addEventListener('mousedown', (e) => {
      if (sheetListMenu && !sheetListMenu.contains(e.target) && e.target.id !== 'btnSheetList') closeSheetList();
    });

    let startCollapsed = false;
    try { startCollapsed = localStorage.getItem('reunion123_ribbon_collapsed') === '1'; } catch (e) { /* ignore */ }
    setRibbonCollapsed(startCollapsed);
    document.getElementById('btnToggleRibbon').addEventListener('click', () => {
      setRibbonCollapsed(!document.body.classList.contains('ribbon-collapsed'));
    });

    // "Ocultar" menu (flowers in 0 / tools)
    const hideMenu = document.getElementById('hideMenu');
    document.getElementById('btnHideMenu').addEventListener('click', (e) => {
      e.stopPropagation();
      // "Revisar > Sin cajas" only in the book that has PegarData
      const hasPegar = !!(workbook && workbook.sheets && workbook.sheets.PegarData);
      document.getElementById('hideMenuReviewHead').style.display = hasPegar ? '' : 'none';
      document.getElementById('btnSinCajas').style.display = hasPegar ? '' : 'none';
      hideMenu.hidden = !hideMenu.hidden;
    });
    document.getElementById('btnSinCajas').addEventListener('click', () => openSinCajasPanel());
    hideMenu.addEventListener('click', (e) => {
      if (e.target.closest('.hide-menu-item')) hideMenu.hidden = true;
    });
    document.addEventListener('mousedown', (e) => {
      if (!hideMenu.hidden && !e.target.closest('.hide-menu-wrap')) hideMenu.hidden = true;
    });
    window.addEventListener('keydown', (e) => {
      if (e.ctrlKey && e.key === 'F1') {
        e.preventDefault();
        setRibbonCollapsed(!document.body.classList.contains('ribbon-collapsed'));
      }
    }, true);

    // Autofilter dropdown buttons (captured before the grid's own selection logic)
    gridBody.addEventListener('mousedown', (e) => {
      const btn = e.target.closest('.af-btn');
      if (!btn) return;
      e.preventDefault();
      e.stopPropagation();
      closeInlineEditor(true);
      if (afMenu && afMenu.dataset.for === btn.dataset.af) { closeFilterMenu(); return; }
      openFilterMenu(btn);
      if (afMenu) afMenu.dataset.for = btn.dataset.af;
    }, true);
    window.addEventListener('mousedown', (e) => {
      if (afMenu && !afMenu.contains(e.target) && !e.target.closest('.af-btn')) closeFilterMenu();
    });
    window.addEventListener('keydown', (e) => {
      if (afMenu && e.key === 'Escape') { e.stopPropagation(); closeFilterMenu(); }
    }, true);

    // Column Header Click -> Select Entire Column
    gridHead.addEventListener('mousedown', (e) => {
      const cornerTh = e.target.closest('th.corner-header');
      if (cornerTh) {
        e.preventDefault();
        const sheet = workbook.sheets[activeSheet];
        const maxColStr = indexToCol(sheet.maxCol || 20);
        const maxR = Math.max(getLastRealRow(activeSheet), sheet.maxRow || 100);
        selectRange('A1', `${maxColStr}${maxR}`, true);
        return;
      }
      const colTh = e.target.closest('th[data-col]');
      if (!colTh) return;
      e.preventDefault();
      closeInlineEditor(true);
      const colStr = colTh.getAttribute('data-col');
      const sheet = workbook.sheets[activeSheet];
      const maxR = Math.max(getLastRealRow(activeSheet), sheet.maxRow || 100);
      const anchor = e.shiftKey ? (parseCoord(selectedCoord) || { colStr: 'A' }).colStr : colStr;
      selectRange(`${anchor}1`, `${colStr}${maxR}`, true);
      if (e.button === 0) headerDrag = { axis: 'col', anchor, lastRow: maxR, lastCol: colStr };
    });
    gridHead.addEventListener('mouseover', (e) => {
      if (!headerDrag || headerDrag.axis !== 'col') return;
      const th = e.target.closest('th[data-col]');
      if (th) dragHeaderTo(null, th.getAttribute('data-col'));
    });

    // Grid click, drag-to-select, fill handle drag & row header click
    gridBody.addEventListener('mousedown', (e) => {
      if (e.button !== 0) return;

      const fillHandle = e.target.closest('.cell-fill-handle');
      if (fillHandle) {
        e.preventDefault();
        e.stopPropagation();
        closeInlineEditor(true);
        if (lockedEdit()) return; // REUNION BLOQUEADA: no fill drag
        if (totalProHitBounds(getSelectionBounds())) return; // TOTAL PRO: no fill drag from it
        isDraggingFillHandle = true;
        fillPreviewTargetCoord = null;
        return;
      }

      const rowTh = e.target.closest('th.row-header[data-row]');
      if (rowTh) {
        e.preventDefault();
        closeInlineEditor(true);
        const r = Number(rowTh.getAttribute('data-row'));
        const sheet = workbook.sheets[activeSheet];
        const maxColStr = indexToCol(sheet.maxCol || 20);
        const anchor = e.shiftKey ? (parseCoord(selectedCoord) || { row: r }).row : r;
        selectRange(`A${anchor}`, `${maxColStr}${r}`, true);
        headerDrag = { axis: 'row', anchor, lastCol: maxColStr, lastRow: r };
        return;
      }

      const td = e.target.closest('td[data-coord]');
      if (!td) return;
      const coord = td.getAttribute('data-coord');

      const editingInput = getFormulaEditingInput();
      if (editingInput && canInsertReference(editingInput) && !(inlineEditor && e.target === inlineEditor.input)) {
        e.preventDefault();
        const continuing = refPick && refPick.input === editingInput && editingInput.selectionStart === refPick.end;
        if (!continuing) {
          const pos = editingInput.selectionStart;
          refPick = { input: editingInput, start: pos, end: pos };
        }
        refPick.anchor = e.shiftKey && continuing ? refPick.anchor : coord;
        refPick.focus = coord;
        refPick.dragging = true;
        writePickedReference();
        return;
      }

      if (inlineEditor && inlineEditor.coord !== coord) {
        closeInlineEditor(true);
      }
      if (!inlineEditor) {
        e.preventDefault();
        if (document.activeElement === formulaInput || document.activeElement === cellNameBox) document.activeElement.blur();
        isDraggingSelection = true;
        selectCell(coord, e.shiftKey);
      }
    });

    // extend a whole-row / whole-column selection to `row` or `col` (whichever applies)
    const dragHeaderTo = (row, col) => {
      const d = headerDrag;
      if (d.axis === 'row' && row && row !== d.lastRow) {
        d.lastRow = row;
        selectRange(`A${d.anchor}`, `${d.lastCol}${row}`, true);
      } else if (d.axis === 'col' && col && col !== d.lastCol) {
        d.lastCol = col;
        selectRange(`${d.anchor}1`, `${col}${d.lastRow}`, true);
      }
    };
    const dragActive = () => isDraggingSelection || isDraggingFillHandle || !!headerDrag || !!(refPick && refPick.dragging);
    const dragOverCell = (td) => {
      if (!td) return;
      const coord = td.getAttribute('data-coord');
      if (headerDrag) {
        const p = parseCoord(coord);
        if (p) dragHeaderTo(p.row, p.colStr);
        return;
      }
      if (refPick && refPick.dragging) {
        if (coord !== refPick.focus) {
          refPick.focus = coord;
          writePickedReference();
        }
        return;
      }
      if (isDraggingFillHandle) {
        updateFillHandlePreview(coord);
      } else if (isDraggingSelection) {
        if (selectionEndCoord !== coord) {
          selectCell(coord, true);
        }
      }
    };

    gridBody.addEventListener('mouseover', (e) => {
      if (!dragActive()) return;
      if (headerDrag && headerDrag.axis === 'row') {
        const tr = e.target.closest('tr[data-row]');
        if (tr) dragHeaderTo(Number(tr.dataset.row), null);
        return;
      }
      dragOverCell(e.target.closest('td[data-coord]'));
    });

    // Excel-like auto-scroll while dragging past the edge of the scrollable area
    let dragPointer = null;
    let dragScrollTimer = null;
    const stopDragScroll = () => {
      if (dragScrollTimer) clearInterval(dragScrollTimer);
      dragScrollTimer = null;
      dragPointer = null;
    };
    const dragAutoScroll = () => {
      if (!dragActive() || !dragPointer) { stopDragScroll(); return; }
      const vp = document.getElementById('spreadsheetViewport');
      const r = vp.getBoundingClientRect();
      const head = gridHead;
      const frozenRow = gridBody.querySelector('td.frozen-row-edge');
      const frozenCol = gridBody.querySelector('td.frozen-col-edge');
      const rowHead = gridBody.querySelector('th.row-header');
      const top = frozenRow ? frozenRow.getBoundingClientRect().bottom : (head ? head.getBoundingClientRect().bottom : r.top);
      const left = frozenCol ? frozenCol.getBoundingClientRect().right : (rowHead ? rowHead.getBoundingClientRect().right : r.left);
      const right = r.left + vp.clientWidth;
      const bottom = r.top + vp.clientHeight;
      const { x, y } = dragPointer;
      const speed = d => Math.min(80, Math.max(8, d));
      let dx = 0, dy = 0;
      if (x > right - 12) dx = speed(x - (right - 12));
      else if (x < left + 4 && vp.scrollLeft > 0) dx = -speed(left + 4 - x);
      if (y > bottom - 12) dy = speed(y - (bottom - 12));
      else if (y < top + 4 && vp.scrollTop > 0) dy = -speed(top + 4 - y);
      if (!dx && !dy) return;
      vp.scrollLeft += dx;
      vp.scrollTop += dy;
      const cx = Math.min(Math.max(x, left + 3), right - 3);
      const cy = Math.min(Math.max(y, top + 3), bottom - 3);
      setTimeout(() => {
        const el = document.elementFromPoint(cx, cy);
        dragOverCell(el && el.closest ? el.closest('td[data-coord]') : null);
      }, 0);
    };
    window.addEventListener('mousemove', (e) => {
      if (!dragActive()) return;
      dragPointer = { x: e.clientX, y: e.clientY };
      if (!dragScrollTimer) dragScrollTimer = setInterval(dragAutoScroll, 40);
    });

    window.addEventListener('mouseup', () => {
      stopDragScroll();
      if (refPick && refPick.dragging) {
        refPick.dragging = false;
        refPick.input.focus();
        refPick.input.setSelectionRange(refPick.end, refPick.end);
      }
      if (isDraggingFillHandle) {
        isDraggingFillHandle = false;
        commitFillHandleDrag();
      }
      if (isDraggingSelection) {
        isDraggingSelection = false;
        if (formatPainterActive) applyFormatPainterToSelection();
      }
      headerDrag = null;
    });

    gridBody.addEventListener('dblclick', (e) => {
      const td = e.target.closest('td[data-coord]');
      if (!td) return;
      startInlineEdit(td.getAttribute('data-coord'));
    });

    // Formula Bar & Name Box
    cellNameBox.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Enter') {
        e.preventDefault();
        const raw = cellNameBox.value.trim().toUpperCase();
        if (raw.includes(':')) {
          const [startStr, endStr] = raw.split(':');
          selectRange(startStr, endStr);
        } else {
          selectCell(raw, false);
        }
        cellNameBox.blur();
      }
    });

    formulaInput.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Enter') {
        e.preventDefault();
        endReferencePick();
        const val = formulaInput.value;
        const target = selectedCoord;
        if (inlineEditor) closeInlineEditor(false);
        setCellContent(activeSheet, target, val);
        formulaInput.blur();
        moveSelection(1, 0);
      } else if (e.key === 'Escape') {
        endReferencePick();
        if (inlineEditor) closeInlineEditor(false);
        selectCell(selectedCoord, false);
        formulaInput.blur();
      }
    });

    formulaInput.addEventListener('input', () => {
      if (inlineEditor) inlineEditor.input.value = formulaInput.value;
      updateFormulaRefHighlight(formulaInput.value);
    });
    formulaInput.addEventListener('focus', () => updateFormulaRefHighlight(formulaInput.value));
    formulaInput.addEventListener('blur', () => {
      setTimeout(() => {
        if (!inlineEditor && document.activeElement !== formulaInput) clearFormulaRefHighlight();
      }, 0);
    });

    document.getElementById('formatToolbar').addEventListener('mousedown', (e) => {
      if (inlineEditor && !e.target.closest('select')) {
        e.preventDefault();
        closeInlineEditor(true);
      }
    });

    // System Clipboard Copy / Cut
    const onNativeCopy = (isCut) => (e) => {
      if (document.body.classList.contains('modal-open')) return;
      const activeTag = document.activeElement?.tagName;
      if (activeTag === 'INPUT' || activeTag === 'SELECT' || activeTag === 'TEXTAREA') return;
      copySelection(isCut);
      if (e.clipboardData && clipboardState) {
        e.preventDefault();
        e.clipboardData.setData('text/plain', clipboardState.tsv);
      }
    };
    window.addEventListener('copy', onNativeCopy(false));
    window.addEventListener('cut', onNativeCopy(true));

    // System Clipboard Paste
    window.addEventListener('paste', (e) => {
      if (document.body.classList.contains('modal-open')) return;
      const activeTag = document.activeElement?.tagName;
      if (activeTag === 'INPUT' || activeTag === 'SELECT' || activeTag === 'TEXTAREA') return;

      e.preventDefault();
      const pastedText = (e.clipboardData || window.clipboardData)?.getData('text/plain') || '';
      if (clipboardState && (!pastedText || normalizeClipboardText(pastedText) === normalizeClipboardText(clipboardState.tsv))) {
        pasteInternalClipboard();
      } else if (pastedText) {
        pasteDataMatrix(normalizeClipboardText(pastedText).split('\n').map(line => line.split('\t')));
      }
    });

    // Global Keyboard Navigation & Excel Shortcuts
    window.addEventListener('keydown', (e) => {
      if (document.body.classList.contains('modal-open')) return;
      const activeTag = document.activeElement?.tagName;
      if (activeTag === 'INPUT' || activeTag === 'SELECT' || activeTag === 'TEXTAREA') return;

      const keyLow = e.key.toLowerCase();

      if ((e.ctrlKey || e.metaKey) && keyLow === 'z') {
        e.preventDefault();
        undo();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && keyLow === 'y') {
        e.preventDefault();
        redo();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && (keyLow === 'c' || keyLow === 'x')) {
        return; // handled by the native 'copy' / 'cut' events
      }
      if ((e.ctrlKey || e.metaKey) && keyLow === 'v') {
        return; // handled by the native 'paste' event (no clipboard permission needed)
      }
      if ((e.ctrlKey || e.metaKey) && keyLow === 'd') {
        e.preventDefault();
        fillSelectionDown();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && keyLow === 'r') {
        e.preventDefault();
        fillSelectionRight();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && keyLow === 'a') {
        e.preventDefault();
        const sheet = workbook.sheets[activeSheet];
        const maxColStr = indexToCol(sheet.maxCol || 20);
        const maxR = Math.max(getLastRealRow(activeSheet), sheet.maxRow || 100);
        selectRange('A1', `${maxColStr}${maxR}`, true);
        return;
      }
      if ((e.ctrlKey || e.metaKey) && keyLow === 's') {
        e.preventDefault();
        saveWorkbookState();
        showToast('Workbook saved');
        return;
      }
      if ((e.ctrlKey || e.metaKey) && keyLow === 'b') {
        e.preventDefault();
        toggleBoldSelection();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && keyLow === 'i') {
        e.preventDefault();
        toggleItalicSelection();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && keyLow === 'u') {
        e.preventDefault();
        toggleUnderlineSelection();
        return;
      }
      if (e.key === 'Escape' && formatPainterActive) {
        e.preventDefault();
        stopFormatPainter();
        return;
      }

      if (e.key === 'Escape') {
        if (clipboardState) {
          clipboardState = null;
          highlightSelectedCellInDOM();
          showToast('Copy selection cleared');
        } else {
          selectCell(selectedCoord, false);
        }
        return;
      }

      if (e.key === 'ArrowDown') { e.preventDefault(); moveSelection(1, 0, e.shiftKey, e.repeat); }
      else if (e.key === 'ArrowUp') { e.preventDefault(); moveSelection(-1, 0, e.shiftKey, e.repeat); }
      else if (e.key === 'ArrowRight') { e.preventDefault(); moveSelection(0, 1, e.shiftKey, e.repeat); }
      else if (e.key === 'ArrowLeft') { e.preventDefault(); moveSelection(0, -1, e.shiftKey, e.repeat); }
      else if (e.key === 'Tab') { e.preventDefault(); moveSelection(0, e.shiftKey ? -1 : 1, false); }
      else if ((e.ctrlKey || e.metaKey) && (e.key === '+' || e.key === '=')) {
        e.preventDefault();
        const { minRow } = getSelectionBounds();
        insertRowsAt(minRow, 1);
      } else if ((e.ctrlKey || e.metaKey) && e.key === '-') {
        e.preventDefault();
        deleteSelectedRows();
      } else if (e.key === 'Enter' && isLockedSheet(activeSheet)) {
        e.preventDefault();
        moveSelection(e.shiftKey ? -1 : 1, 0);
      } else if (e.key === 'Enter' || e.key === 'F2') {
        e.preventDefault();
        startInlineEdit(selectedCoord);
      } else if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        clearSelectedRange();
      } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
        e.preventDefault();
        startInlineEdit(selectedCoord, e.key);
      }
    });

    // Infinite scroll-to-bottom auto-expansion
    const viewportEl = document.getElementById('spreadsheetViewport');
    if (viewportEl) {
      viewportEl.addEventListener('scroll', onViewportScroll, { passive: true });
      viewportEl.addEventListener('scroll', () => {
        if (viewportEl.scrollTop + viewportEl.clientHeight >= viewportEl.scrollHeight - 25) {
          const sheet = workbook?.sheets?.[activeSheet];
          if (sheet && (sheet.maxRow || 100) < 2500) {
            sheet.maxRow = (sheet.maxRow || 100) + 150; // fewer, larger extensions while scrolling down
            renderSheet();
          }
        }
      });
    }

    // Excel Right-Click Context Menu
    const ctxMenu = document.createElement('div');
    ctxMenu.className = 'excel-context-menu no-print';
    document.body.appendChild(ctxMenu);

    const hideCtxMenu = () => {
      ctxMenu.style.display = 'none';
    };

    window.addEventListener('mousedown', (e) => {
      if (!ctxMenu.contains(e.target)) hideCtxMenu();
    });

    gridBody.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      closeInlineEditor(true);

      const rowTh = e.target.closest('th.row-header[data-row]');
      const td = e.target.closest('td[data-coord]');
      if (rowTh) {
        const r = Number(rowTh.getAttribute('data-row'));
        const sheet = workbook.sheets[activeSheet];
        const maxColStr = indexToCol(sheet.maxCol || 20);
        selectRange(`A${r}`, `${maxColStr}${r}`, true);
      } else if (td) {
        const coord = td.getAttribute('data-coord');
        const p = parseCoord(coord);
        const b = getSelectionBounds();
        if (p && (p.row < b.minRow || p.row > b.maxRow || p.col < b.minCol || p.col > b.maxCol)) {
          selectCell(coord, false);
        }
      }

      const bounds = getSelectionBounds();

      ctxMenu.innerHTML = `
        <button class="excel-context-item" data-ctx="copy">
          <span>📋 Copy</span><span class="excel-context-shortcut">Ctrl+C</span>
        </button>
        <button class="excel-context-item" data-ctx="cut">
          <span>✂️ Cut</span><span class="excel-context-shortcut">Ctrl+X</span>
        </button>
        <button class="excel-context-item" data-ctx="paste">
          <span>📥 Paste</span><span class="excel-context-shortcut">Ctrl+V</span>
        </button>
        <button class="excel-context-item" data-ctx="clear">
          <span>🧹 Clear Contents</span><span class="excel-context-shortcut">Del</span>
        </button>
        <div class="excel-context-divider"></div>
        <button class="excel-context-item" data-ctx="insert-above">
          <span>➕ Insert 1 Row Above (Row ${bounds.minRow})</span><span class="excel-context-shortcut">Ctrl++</span>
        </button>
        <button class="excel-context-item" data-ctx="insert-below">
          <span>➕ Insert 1 Row Below</span>
        </button>
        <button class="excel-context-item" data-ctx="insert-5">
          <span>➕ Insert 5 Rows Here</span>
        </button>
        <button class="excel-context-item danger" data-ctx="delete-row">
          <span>🗑️ Delete Selected Row(s)</span><span class="excel-context-shortcut">Ctrl+-</span>
        </button>
        <div class="excel-context-divider"></div>
        <button class="excel-context-item" data-ctx="add-50-rows">
          <span>⬇️ Add 50 More Rows at Bottom</span>
        </button>
        <button class="excel-context-item" data-ctx="add-5-cols">
          <span>➡️ Add 5 More Columns to Right</span>
        </button>
      `;

      ctxMenu.style.display = 'flex';
      const menuW = 265;
      const menuH = 340;
      ctxMenu.style.left = `${Math.min(window.innerWidth - menuW - 10, e.clientX)}px`;
      ctxMenu.style.top = `${Math.min(window.innerHeight - menuH - 10, e.clientY)}px`;
    });

    ctxMenu.addEventListener('click', (e) => {
      const btn = e.target.closest('[data-ctx]');
      if (!btn) return;
      const action = btn.getAttribute('data-ctx');
      hideCtxMenu();
      const bounds = getSelectionBounds();

      if (action === 'copy') copySelection(false);
      else if (action === 'cut') copySelection(true);
      else if (action === 'paste') pasteFromClipboard();
      else if (action === 'clear') clearSelectedRange();
      else if (action === 'insert-above') insertRowsAt(bounds.minRow, 1);
      else if (action === 'insert-below') insertRowsAt(bounds.maxRow + 1, 1);
      else if (action === 'insert-5') insertRowsAt(bounds.minRow, 5);
      else if (action === 'delete-row') deleteSelectedRows();
      else if (action === 'add-50-rows') expandGridDimensions(50, 0);
      else if (action === 'add-5-cols') expandGridDimensions(0, 5);
      else if (action === 'sheet-add') addNewSheet();
      else if (action === 'historial') window.HistorialPosco.abrir(btn.getAttribute('data-anio'));
      else if (action === 'sheet-rename') {
        const targetSheet = btn.getAttribute('data-target-sheet') || activeSheet;
        renameSheet(targetSheet);
      } else if (action === 'sheet-duplicate') {
        const targetSheet = btn.getAttribute('data-target-sheet') || activeSheet;
        duplicateSheet(targetSheet);
      } else if (action === 'sheet-delete') {
        const targetSheet = btn.getAttribute('data-target-sheet') || activeSheet;
        deleteSheet(targetSheet);
      } else if (action === 'sheet-hide' || action === 'sheet-unhide') {
        const targetSheet = btn.getAttribute('data-target-sheet');
        const target = workbook.sheets[targetSheet];
        if (!target) return;
        if (lockedEdit([targetSheet])) return; // REUNION BLOQUEADA
        pushUndoState([targetSheet]);
        if (action === 'sheet-hide') {
          target.hidden = 'hidden';
          if (activeSheet === targetSheet) activeSheet = visibleSheets()[0];
        } else {
          delete target.hidden;
          activeSheet = targetSheet;
        }
        renderSheetTabs();
        renderSheet();
        selectCell('A1', false);
        markSheetDirty(targetSheet);
        saveWorkbookState();
      }
    });

    // Sheet Tabs Click, Close Button & Double-Click Rename
    // Drag a tab to reorder the sheets (before / after the tab you drop on, or at the end)
    let draggingTab = null;
    const clearTabDrop = () => sheetTabsList.querySelectorAll('.drop-before, .drop-after').forEach(el => el.classList.remove('drop-before', 'drop-after'));
    const tabDropTarget = (e) => {
      const tab = e.target.closest('.sheet-tab[data-sheet]');
      if (tab) {
        const r = tab.getBoundingClientRect();
        return { tab, after: e.clientX > r.left + r.width / 2 };
      }
      const tabs = sheetTabsList.querySelectorAll('.sheet-tab[data-sheet]');
      return tabs.length ? { tab: tabs[tabs.length - 1], after: true } : null;
    };
    sheetTabsList.addEventListener('dragstart', (e) => {
      const tab = e.target.closest('.sheet-tab[data-sheet]');
      if (!tab) return;
      draggingTab = tab.getAttribute('data-sheet');
      e.dataTransfer.effectAllowed = 'move';
      e.dataTransfer.setData('text/plain', draggingTab);
      tab.classList.add('dragging');
    });
    sheetTabsList.addEventListener('dragover', (e) => {
      if (!draggingTab) return;
      e.preventDefault();
      e.dataTransfer.dropEffect = 'move';
      const t = tabDropTarget(e);
      clearTabDrop();
      if (t && t.tab.getAttribute('data-sheet') !== draggingTab) t.tab.classList.add(t.after ? 'drop-after' : 'drop-before');
      // near the edges, scroll the tab strip
      const r = sheetTabsList.getBoundingClientRect();
      if (e.clientX < r.left + 30) sheetTabsList.scrollLeft -= 12;
      else if (e.clientX > r.right - 30) sheetTabsList.scrollLeft += 12;
    });
    sheetTabsList.addEventListener('drop', (e) => {
      if (!draggingTab) return;
      e.preventDefault();
      const t = tabDropTarget(e);
      const target = t && t.tab.getAttribute('data-sheet');
      if (target && target !== draggingTab && !lockedEdit([draggingTab])) { // REUNION BLOQUEADA: its tab stays
        const order = workbook.sheetOrder.filter(n => n !== draggingTab);
        order.splice(order.indexOf(target) + (t.after ? 1 : 0), 0, draggingTab);
        workbook.sheetOrder = order;
        renderSheetTabs();
        saveWorkbookState();
        showToast(`"${draggingTab}" movida`);
      }
    });
    sheetTabsList.addEventListener('dragend', () => {
      draggingTab = null;
      clearTabDrop();
      sheetTabsList.querySelectorAll('.sheet-tab.dragging').forEach(el => el.classList.remove('dragging'));
    });

    sheetTabsList.addEventListener('click', (e) => {
      const closeBtn = e.target.closest('[data-delete-sheet]');
      if (closeBtn) {
        e.stopPropagation();
        deleteSheet(closeBtn.getAttribute('data-delete-sheet'));
        return;
      }
      const btn = e.target.closest('.sheet-tab[data-sheet]');
      if (!btn) return;
      switchSheet(btn.getAttribute('data-sheet'));
    });

    sheetTabsList.addEventListener('dblclick', (e) => {
      if (e.target.closest('[data-delete-sheet]')) return;
      const btn = e.target.closest('.sheet-tab[data-sheet]');
      if (!btn) return;
      renameSheet(btn.getAttribute('data-sheet'));
    });

    sheetTabsList.addEventListener('contextmenu', (e) => {
      const btn = e.target.closest('.sheet-tab[data-sheet]');
      if (!btn) return;
      e.preventDefault();
      closeInlineEditor(true);
      const targetSheet = btn.getAttribute('data-sheet');
      const order = visibleSheets();
      const canDelete = order.length > 1;
      const hiddenList = (workbook.sheetOrder || []).filter(n => workbook.sheets[n] && workbook.sheets[n].hidden === 'hidden');
      // historial de POSCO: hojas ocultas que viven aparte del libro (historial.js)
      const histList = WB_KEY === 'reunion' && window.HistorialPosco ? window.HistorialPosco.anios() : [];

      ctxMenu.innerHTML = `
        <button class="excel-context-item" data-ctx="sheet-add">
          <span>➕ Insert New Sheet</span>
        </button>
        <button class="excel-context-item" data-ctx="sheet-duplicate" data-target-sheet="${escapeHtml(targetSheet)}">
          <span>📑 Duplicate "${escapeHtml(targetSheet)}"</span>
        </button>
        <button class="excel-context-item" data-ctx="sheet-rename" data-target-sheet="${escapeHtml(targetSheet)}">
          <span>✏️ Rename</span>
        </button>
        ${canDelete ? `
        <button class="excel-context-item" data-ctx="sheet-hide" data-target-sheet="${escapeHtml(targetSheet)}">
          <span>🙈 Ocultar "${escapeHtml(targetSheet)}"</span>
        </button>` : ''}
        ${hiddenList.map(n => `
        <button class="excel-context-item" data-ctx="sheet-unhide" data-target-sheet="${escapeHtml(n)}">
          <span>👁 Mostrar "${escapeHtml(n)}"</span>
        </button>`).join('')}
        ${histList.map(a => `
        <button class="excel-context-item" data-ctx="historial" data-anio="${a}">
          <span>👁 Mostrar "POSCO ${a}"</span>
        </button>`).join('')}
        ${canDelete ? `
        <div class="excel-context-divider"></div>
        <button class="excel-context-item danger" data-ctx="sheet-delete" data-target-sheet="${escapeHtml(targetSheet)}">
          <span>🗑️ Delete "${escapeHtml(targetSheet)}"</span>
        </button>` : ''}
      `;

      ctxMenu.style.display = 'flex';
      const menuW = 230;
      const menuH = 200 + (hiddenList.length + histList.length) * 34;
      ctxMenu.style.left = `${Math.min(window.innerWidth - menuW - 10, e.clientX)}px`;
      ctxMenu.style.top = `${Math.max(10, e.clientY - menuH)}px`;
    });

    document.getElementById('btnAddSheet').addEventListener('click', addNewSheet);

    document.getElementById('btnPrevSheet').addEventListener('click', () => {
      const order = visibleSheets();
      const idx = order.indexOf(activeSheet);
      if (idx > 0) switchSheet(order[idx - 1]);
    });
    document.getElementById('btnNextSheet').addEventListener('click', () => {
      const order = visibleSheets();
      const idx = order.indexOf(activeSheet);
      if (idx < order.length - 1) switchSheet(order[idx + 1]);
    });

    // Utility buttons
    document.getElementById('btnUndo').addEventListener('click', undo);
    document.getElementById('btnRedo').addEventListener('click', redo);
    document.getElementById('btnExportCsv').addEventListener('click', exportActiveSheetCsv);
    document.getElementById('btnActualizarData')?.addEventListener('click', actualizarDataDesdePosco);
    document.getElementById('btnActualizarInventario')?.addEventListener('click', actualizarInventarioDesdePosco);
    document.getElementById('btnActualizarInventarioViernes')?.addEventListener('click', actualizarInventarioViernes);

    document.getElementById('btnResetWorkbook')?.addEventListener('click', async () => {
      if (!confirm('Clear and reset workbook to blank?')) return;
      localStorage.removeItem(BACKUP_KEY);
      const res = await fetch(`/api/reset${API_Q}`, { method: 'POST' });
      workbook = await res.json();
      activeSheet = workbook.sheetOrder[0] || 'Sheet1';
      engine = new window.FormulaEngine(workbook);
      engine.recalculateAll();
      renderSheetTabs();
      renderSheet();
      selectCell('A1', false);
      showToast('Workbook reset');
    });

    // Zoom controls
    document.getElementById('btnZoomIn').addEventListener('click', () => {
      zoomLevel = Math.min(140, zoomLevel + 10);
      sheetCanvasWrapper.style.zoom = `${zoomLevel}%`;
      document.getElementById('zoomLabel').textContent = `${zoomLevel}%`;
    });
    document.getElementById('btnZoomOut').addEventListener('click', () => {
      zoomLevel = Math.max(60, zoomLevel - 10);
      sheetCanvasWrapper.style.zoom = `${zoomLevel}%`;
      document.getElementById('zoomLabel').textContent = `${zoomLevel}%`;
    });

    // Format Toolbar: Clipboard group
    btnPaste.addEventListener('click', pasteFromClipboard);
    btnCut.addEventListener('click', () => copySelection(true));
    btnCopy.addEventListener('click', () => copySelection(false));

    // Format Toolbar: font family / size
    fontFamilySelect.addEventListener('change', () => setFontFamilySelection(fontFamilySelect.value));
    fontSizeSelect.addEventListener('change', () => setFontSizeSelection(Number(fontSizeSelect.value)));
    btnGrowFont.addEventListener('click', () => growShrinkFontSelection(2));
    btnShrinkFont.addEventListener('click', () => growShrinkFontSelection(-2));

    // Format Toolbar: bold / italic / underline / strikethrough
    btnBold.addEventListener('click', toggleBoldSelection);
    btnItalic.addEventListener('click', toggleItalicSelection);
    btnUnderline.addEventListener('click', toggleUnderlineSelection);
    btnStrike.addEventListener('click', toggleStrikeSelection);

    // Format Toolbar: font & fill color
    // Font & fill color: split buttons with Excel-style palettes
    const THEME_COLORS = ['#FFFFFF', '#000000', '#E7E6E6', '#44546A', '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'];
    const THEME_TINTS = ['#F2F2F2', '#7F7F7F', '#D0CECE', '#D6DCE4', '#D9E1F2', '#FCE4D6', '#EDEDED', '#FFF2CC', '#DDEBF7', '#E2EFDA'];
    const STANDARD_COLORS = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];

    function setColorOnSelection(target, val, bounds, withUndo = true) {
      applyStyleToSelection(s => { if (val) s[target] = val; else delete s[target]; }, bounds, withUndo);
      if (val) {
        if (target === 'bg') { lastFillColor = val; fillColorSwatch.style.background = val; }
        else { lastFontColor = val; fontColorSwatch.style.background = val; }
      }
    }

    function buildPalette(menu) {
      const target = menu.getAttribute('data-target');
      const swatches = colors => `<div class="fmt-palette-row">${colors.map(c =>
        `<button type="button" class="fmt-swatch" data-color="${c}" title="${c}" style="background:${c}"></button>`).join('')}</div>`;
      menu.innerHTML = `
        <button type="button" class="fmt-palette-action" data-color="">${target === 'bg' ? '⊘ Sin relleno' : '■ Automático'}</button>
        <div class="fmt-palette-title">Colores del tema</div>
        ${swatches(THEME_COLORS)}${swatches(THEME_TINTS)}
        <div class="fmt-palette-title">Colores estándar</div>
        ${swatches(STANDARD_COLORS)}
        <label class="fmt-palette-action">🎨 Más colores…<input type="color" value="${target === 'bg' ? lastFillColor : lastFontColor}"></label>`;

      let pickerBounds = null;
      let pickerUndoPushed = false;
      const picker = menu.querySelector('input[type="color"]');
      picker.addEventListener('click', () => {
        pickerBounds = getSelectionBounds();
        pickerUndoPushed = false;
      });
      picker.addEventListener('input', () => {
        if (!pickerBounds) pickerBounds = getSelectionBounds();
        setColorOnSelection(target, picker.value, pickerBounds, !pickerUndoPushed);
        pickerUndoPushed = true;
      });

      menu.addEventListener('click', (e) => {
        const sw = e.target.closest('[data-color]');
        if (!sw) return;
        setColorOnSelection(target, sw.getAttribute('data-color'));
        closeAllFormatDropdowns();
      });
    }
    buildPalette(fillColorMenu);
    buildPalette(fontColorMenu);

    btnFillColor.addEventListener('click', () => setColorOnSelection('bg', lastFillColor));
    btnFontColor.addEventListener('click', () => setColorOnSelection('color', lastFontColor));
    [[btnFillColorMenu, fillColorMenu], [btnFontColorMenu, fontColorMenu]].forEach(([btn, menu]) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const wasOpen = menu.classList.contains('open');
        closeAllFormatDropdowns();
        if (!wasOpen) menu.classList.add('open');
      });
    });

    // Format Toolbar: horizontal & vertical alignment
    btnAlignLeft.addEventListener('click', () => setAlignSelection('left'));
    btnAlignCenter.addEventListener('click', () => setAlignSelection('center'));
    btnAlignRight.addEventListener('click', () => setAlignSelection('right'));
    btnValignTop.addEventListener('click', () => setValignSelection('top'));
    btnValignMiddle.addEventListener('click', () => setValignSelection('middle'));
    btnValignBottom.addEventListener('click', () => setValignSelection('bottom'));
    btnWrapText.addEventListener('click', toggleWrapSelection);
    btnMergeCenter.addEventListener('click', toggleMergeCenterSelection);

    // Format Toolbar: dropdowns (borders / number format)
    function closeAllFormatDropdowns() {
      document.querySelectorAll('.fmt-dropdown-menu.open').forEach(el => el.classList.remove('open'));
    }
    btnBorders.addEventListener('click', (e) => {
      e.stopPropagation();
      const wasOpen = borderMenu.classList.contains('open');
      closeAllFormatDropdowns();
      if (!wasOpen) borderMenu.classList.add('open');
    });
    btnNumFmt.addEventListener('click', (e) => {
      e.stopPropagation();
      const wasOpen = numFmtMenu.classList.contains('open');
      closeAllFormatDropdowns();
      if (!wasOpen) numFmtMenu.classList.add('open');
    });
    borderMenu.addEventListener('click', (e) => {
      const btn = e.target.closest('[data-border]');
      if (!btn) return;
      applyBorderPreset(btn.getAttribute('data-border'));
      closeAllFormatDropdowns();
    });
    numFmtMenu.addEventListener('click', (e) => {
      const btn = e.target.closest('[data-numfmt]');
      if (!btn) return;
      const fmt = btn.getAttribute('data-numfmt');
      applyStyleToSelection(s => { delete s.nf; if (fmt === 'general') delete s.numFmt; else s.numFmt = fmt; });
      closeAllFormatDropdowns();
    });
    window.addEventListener('mousedown', (e) => {
      if (!e.target.closest('.fmt-dropdown')) closeAllFormatDropdowns();
    });

    // Format Toolbar: quick number format & decimals
    btnCurrencyFmt.addEventListener('click', () => setQuickNumFmtSelection('currency'));
    btnPercentFmt.addEventListener('click', () => setQuickNumFmtSelection('percent'));
    btnCommaFmt.addEventListener('click', () => setQuickNumFmtSelection('number'));
    btnDecimalInc.addEventListener('click', () => adjustDecimalsSelection(1));
    btnDecimalDec.addEventListener('click', () => adjustDecimalsSelection(-1));

    // Format Toolbar: format painter & clear formatting
    btnFormatPainter.addEventListener('click', () => {
      if (formatPainterActive) stopFormatPainter();
      else startFormatPainter();
    });
    btnClearFormat.addEventListener('click', clearFormatSelection);

    document.getElementById('btnUnlockSheet')?.addEventListener('click', () => setLockedSheetOpen(!lockedSheetOpen));

    document.getElementById('btnZeroRows')?.addEventListener('click', () => {
      const sheet = workbook.sheets[activeSheet];
      if (!sheet) return;
      sheet.showZeroRows = !sheet.showZeroRows;
      renderSheet();
      saveWorkbookState();
      showToast(sheet.showZeroRows ? 'Se muestran las flores en 0' : 'Flores en 0 ocultas');
    });
  }

  window.MauriApp = {
    getWorkbook: () => workbook,
    getWorkbookKey: () => WB_KEY,
    toast: (msg, isWarn) => showToast(msg, isWarn),
    getSelectionBounds: () => getSelectionBounds(),
    selectCoord: coord => selectCell(coord, false),
    getActiveSheet: () => activeSheet,
    getEngine: () => { settleNow(); return engine; }, // always with the final values
    // still calculating or being updated: what only draws or refreshes by itself waits for it
    busy: () => !engine || !!engine.pending || staleView || streamingBooks.has(WB_KEY),
    loadBook: key => loadBook(key),
    editing: () => !!inlineEditor,
    recalcSoon: () => { recalcSoon(); const eng = engine; return new Promise(resolve => eng.whenDone(resolve)); },
    pushUndo: names => pushUndoState(names),
    markDirty: name => markSheetDirty(name),
    save: () => saveWorkbookState(),
    // a book already loaded in this page (null when it isn't): reqbadges.js reads Reunion from here
    getCachedWorkbook: key => {
      const eng = workbookEngineCache.get(key);
      if (eng && eng.pending) eng.settle();
      return workbookCache.get(key) || null;
    },
    recalcAndRender: () => {
      engine.recalculateAll();
      renderSheetTabs();
      renderSheet();
      highlightSelectedCellInDOM();
      updateStatusMetrics();
    },
    // only the formulas depending on `changes` ([[sheet, coord], ...]; recalculation hooks add theirs)
    recalcCellsAndRender: (changes = []) => {
      const affected = engine.recalculateCells(changes);
      if (inlineEditor) { staleRows = true; return; } // drawn when the edit ends
      refreshValues(affected);
      updateStatusMetrics();
    },
    // repaint only (marks, badges, colors that don't change any value)
    render: () => {
      renderSheet();
      highlightSelectedCellInDOM();
    },
    switchSheet: name => switchSheet(name),
    cellDisplayText: (sheetName, coord) => {
      const sheet = workbook.sheets[sheetName];
      const p = parseCoord(coord);
      return sheet && p ? cellText(sheet, p.row, p.col) : '';
    },
    previewFilterHidden: (name) => {
      const sheet = workbook.sheets[name];
      const keep = sheet.filterHiddenRows;
      recomputeFilterHidden(sheet);
      const computed = sheet.filterHiddenRows;
      sheet.filterHiddenRows = keep;
      return computed;
    },
    showToast: (msg, isWarn) => showToast(msg, isWarn)
  };

  // ---------- Asistente: icono de chat (solo lectura, server.js /api/agente + agente.js) ----------
  (function setupAgente() {
    // conversaciones y dashboards se guardan en ESTA PC (localStorage); nadie más los ve
    const CONV_KEY = 'reunion123_agente_convs';
    const CUR_KEY = 'reunion123_agente_conv_actual';
    const MAX_CONVS = 30;
    const loadConvs = () => { try { return JSON.parse(localStorage.getItem(CONV_KEY) || '[]'); } catch (e) { return []; } };
    const storeConvs = arr => { try { localStorage.setItem(CONV_KEY, JSON.stringify(arr.slice(0, MAX_CONVS))); } catch (e) { /* lleno */ } };
    let convId = sessionStorage.getItem(CUR_KEY) || null;
    let history = (convId && (loadConvs().find(c => c.id === convId) || {}).history) || [];
    // clave secreta de cada plática: con ella el servidor sigue la misma plática (lo que ya consultó y calculó)
    const nuevaClave = () => Array.from(window.crypto.getRandomValues(new Uint8Array(16)), b => b.toString(16).padStart(2, '0')).join('');
    let platica = (convId && (loadConvs().find(c => c.id === convId) || {}).platica) || null;
    let busy = false;
    let info = null;
    let tab = 'chat';

    const fab = document.createElement('button');
    fab.className = 'agente-fab no-print';
    fab.type = 'button';
    fab.title = 'Pregúntale al asistente';
    // flower inspired by the Pacifica Farms logo (assets/asistente-flor.svg)
    const flor = size => `<img src="assets/asistente-flor.svg" width="${size}" height="${size}" alt="" draggable="false">`;
    fab.setAttribute('aria-label', 'Asistente');
    fab.innerHTML = flor(40);
    const panel = document.createElement('div');
    panel.className = 'agente-panel no-print';
    panel.hidden = true;
    panel.innerHTML = `
      <div class="agente-head"><span class="agente-nombre">${flor(34)}Asistente</span><span class="agente-head-btns"><button type="button" data-new title="Empezar una plática nueva">Nueva plática</button><button type="button" data-close title="Cerrar" aria-label="Cerrar">✕</button></span></div>
      <div class="agente-tabs"><button type="button" data-tab="chat" class="active">Chat</button><button type="button" data-tab="convs">Conversaciones</button><button type="button" data-tab="dash">Dashboards</button></div>
      <div class="agente-msgs"></div>
      <div class="agente-list" hidden></div>
      <form class="agente-form">
        <div class="agente-row"><textarea rows="1" aria-label="Tu pregunta" placeholder="Escribe tu pregunta…"></textarea><button type="submit">Enviar</button></div>
      </form>`;
    document.body.appendChild(fab);
    document.body.appendChild(panel);
    const msgs = panel.querySelector('.agente-msgs');
    const listEl = panel.querySelector('.agente-list');
    const form = panel.querySelector('form');
    const input = panel.querySelector('textarea');

    // columns where every answer cell is a number (or empty) go to the right, with their heading
    function alignNumbers(html) {
      const box = document.createElement('div');
      box.innerHTML = html;
      const rows = [...box.querySelectorAll('tr')];
      const isNum = s => /^[-+(]?\s*\$?\s*[-+]?\d[\d,.]*\s*%?\)?$/.test(s);
      const n = rows[0].children.length;
      for (let c = 0; c < n; c++) {
        const vals = rows.slice(1).map(r => (r.children[c] ? r.children[c].textContent.trim() : ''));
        if (vals.some(isNum) && vals.every(v => !v || v === '—' || isNum(v))) rows.forEach(r => r.children[c] && r.children[c].classList.add('num'));
      }
      return `<div class="agente-tabla">${box.innerHTML}</div>`;
    }
    // ready-made questions of the welcome: a click writes it in the box, the person decides whether to send it
    const EJEMPLOS = [
      ['¿Qué flores me faltan esta semana?', 'Requerimiento'],
      ['¿Cuánto inventario hay de ASTER?', 'Inventario'],
      ['Simula 1,000 de MATRICARIA el sábado', 'Simulación: no cambia los datos reales'],
      ['Hazme un dashboard de faltantes por semana', 'Dashboard']
    ];
    msgs.addEventListener('click', e => {
      const b = e.target.closest('.agente-ej');
      if (!b) return;
      input.value = EJEMPLOS[Number(b.dataset.i)][0];
      input.focus();
    });

    function md(text) {
      const lines = escapeHtml(String(text || '')).split('\n');
      const out = [];
      let i = 0;
      const inline = s => s.replace(/\[([^\]]+)\]\((https?:\/\/(?:[^\s()]|\([^\s()]*\))+)\)/g, '<a href="$2" target="_blank" rel="noopener noreferrer">$1</a>').replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/`([^`]+)`/g, '<code>$1</code>');
      while (i < lines.length) {
        const line = lines[i];
        if (/^\s*\|.*\|\s*$/.test(line) && i + 1 < lines.length && /^\s*\|[\s:|-]+\|\s*$/.test(lines[i + 1])) {
          const cells = l => l.trim().replace(/^\||\|$/g, '').split('|').map(c => inline(c.trim()));
          let html = '<table><tr>' + cells(line).map(c => `<th>${c}</th>`).join('') + '</tr>';
          i += 2;
          while (i < lines.length && /^\s*\|.*\|\s*$/.test(lines[i])) { html += '<tr>' + cells(lines[i]).map(c => `<td>${c}</td>`).join('') + '</tr>'; i++; }
          out.push(alignNumbers(html + '</table>'));
          continue;
        }
        if (/^\s*[-*] /.test(line)) {
          let html = '<ul>';
          while (i < lines.length && /^\s*[-*] /.test(lines[i])) { html += `<li>${inline(lines[i].replace(/^\s*[-*] /, ''))}</li>`; i++; }
          out.push(html + '</ul>');
          continue;
        }
        if (/^#{1,4} /.test(line)) { out.push(`<div class="agente-h">${inline(line.replace(/^#+ /, ''))}</div>`); i++; continue; }
        out.push(line.trim() ? `<p>${inline(line)}</p>` : '');
        i++;
      }
      return out.join('');
    }
    // copies one answer with its format (text + HTML), so tables paste into Excel as columns
    function copyAnswer(el, btn) {
      const sel = window.getSelection();
      const range = document.createRange();
      range.selectNodeContents(el);
      sel.removeAllRanges();
      sel.addRange(range);
      let ok = false;
      try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
      sel.removeAllRanges();
      btn.textContent = ok ? 'Copiado ✓' : 'No se pudo';
      setTimeout(() => { btn.textContent = 'Copiar'; }, 1500);
    }
    // size: drag the left edge, the top edge or the top-left corner; remembered on this PC
    const SIZE_KEY = 'reunion123_agente_size';
    const clampSize = (w, h) => [Math.max(320, Math.min(w, window.innerWidth - 36)), Math.max(300, Math.min(h, window.innerHeight - 156))];
    try {
      const s = JSON.parse(localStorage.getItem(SIZE_KEY) || 'null');
      if (s && s.w && s.h) { const [w, h] = clampSize(s.w, s.h); panel.style.width = w + 'px'; panel.style.height = h + 'px'; }
    } catch (e) { /* ignore */ }
    for (const side of ['l', 't', 'tl']) {
      const grip = document.createElement('div');
      grip.className = 'agente-rsz agente-rsz-' + side;
      grip.title = 'Jala para agrandar';
      panel.appendChild(grip);
      grip.addEventListener('mousedown', e => {
        if (e.button !== 0) return;
        e.preventDefault();
        e.stopPropagation();
        const x0 = e.clientX, y0 = e.clientY, w0 = panel.offsetWidth, h0 = panel.offsetHeight;
        document.body.classList.add('agente-resizing');
        const move = ev => {
          const [w, h] = clampSize(side === 't' ? w0 : w0 + (x0 - ev.clientX), side === 'l' ? h0 : h0 + (y0 - ev.clientY));
          panel.style.width = w + 'px';
          panel.style.height = h + 'px';
        };
        const up = () => {
          window.removeEventListener('mousemove', move);
          window.removeEventListener('mouseup', up);
          document.body.classList.remove('agente-resizing');
          try { localStorage.setItem(SIZE_KEY, JSON.stringify({ w: panel.offsetWidth, h: panel.offsetHeight })); } catch (err) { /* ignore */ }
        };
        window.addEventListener('mousemove', move);
        window.addEventListener('mouseup', up);
      });
    }
    const fecha = iso => { try { return new Date(iso).toLocaleString('es-MX', { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' }); } catch (e) { return ''; } };
    function render() {
      panel.querySelectorAll('[data-tab]').forEach(b => b.classList.toggle('active', b.dataset.tab === tab));
      msgs.hidden = tab !== 'chat';
      form.hidden = tab !== 'chat';
      listEl.hidden = tab === 'chat';
      if (tab === 'convs') return renderConvs();
      if (tab === 'dash') return renderDashes();
      msgs.innerHTML = history.length ? '' : `<div class="agente-hola"><div class="agente-hola-t">¿Qué quieres revisar hoy?</div><p>Escribe tu pregunta o empieza con una de estas.</p>${EJEMPLOS.map((x, i) => `<button type="button" class="agente-ej" data-i="${i}">${escapeHtml(x[0])}<span>${escapeHtml(x[1])}</span></button>`).join('')}</div>`;
      const addBot = div => { const fila = document.createElement('div'); fila.className = 'agente-fila'; fila.appendChild(div); msgs.appendChild(fila); };
      for (const m of history) {
        const div = document.createElement('div');
        div.className = 'agente-msg ' + (m.role === 'user' ? 'agente-user' : m.error ? 'agente-bot agente-error' : 'agente-bot');
        if (m.role === 'user') div.textContent = m.text;
        else if (m.error) div.innerHTML = md(m.text);
        else {
          div.innerHTML = `<div class="agente-txt">${md(m.text)}</div><button type="button" class="agente-copy" title="Copiar la respuesta (las tablas se pegan en Excel con sus columnas)">Copiar</button>`;
          div.querySelector('.agente-copy').addEventListener('click', e => copyAnswer(div.querySelector('.agente-txt'), e.currentTarget));
        }
        if (m.role === 'user') msgs.appendChild(div); else addBot(div);
      }
      if (busy) { const d = document.createElement('div'); d.className = 'agente-msg agente-bot agente-wait'; d.innerHTML = '<span></span><span></span><span></span>'; addBot(d); }
      msgs.scrollTop = history.length || busy ? msgs.scrollHeight : 0;
    }
    function renderConvs() {
      const arr = loadConvs();
      listEl.innerHTML = arr.length ? arr.map(c => `<div class="agente-item${c.id === convId ? ' current' : ''}" data-id="${c.id}"><div class="agente-item-main" data-open><div class="agente-item-t">${escapeHtml(c.titulo)}</div><div class="agente-item-d">${fecha(c.fecha)} · ${c.history.length} mensajes</div></div><button type="button" data-del title="Borrar">Borrar</button></div>`).join('')
        : '<div class="agente-empty">Aún no hay conversaciones guardadas en esta PC.</div>';
    }
    function renderDashes() {
      const arr = window.MauriDash ? window.MauriDash.list() : [];
      listEl.innerHTML = arr.length ? arr.map(d => `<div class="agente-item" data-id="${d.id}"><div class="agente-item-main" data-open><div class="agente-item-t">${escapeHtml(d.titulo)}</div><div class="agente-item-d">${fecha(d.actualizado || d.creado)} · ${(d.spec.widgets || []).length} widgets</div></div><button type="button" data-ren title="Cambiar nombre">Renombrar</button><button type="button" data-del title="Borrar">Borrar</button></div>`).join('')
        : '<div class="agente-empty">Aún no hay dashboards en esta PC. Pídele uno al asistente en el Chat.</div>';
    }
    listEl.addEventListener('click', e => {
      const item = e.target.closest('.agente-item');
      if (!item) return;
      const id = item.dataset.id;
      if (tab === 'convs') {
        if (e.target.closest('[data-del]')) { if (confirm('¿Borrar esta conversación de esta PC?')) { storeConvs(loadConvs().filter(c => c.id !== id)); if (id === convId) { convId = null; platica = null; history = []; sessionStorage.removeItem(CUR_KEY); } renderConvs(); } return; }
        if (busy) return;
        const c = loadConvs().find(x => x.id === id);
        if (c) { convId = c.id; platica = c.platica || null; history = c.history; sessionStorage.setItem(CUR_KEY, convId); tab = 'chat'; render(); input.focus(); }
        return;
      }
      if (e.target.closest('[data-del]')) { if (confirm('¿Borrar este dashboard de esta PC?')) { window.MauriDash.remove(id); renderDashes(); } return; }
      if (e.target.closest('[data-ren]')) { const d = window.MauriDash.list().find(x => x.id === id); const t = d && prompt('Nombre del dashboard', d.titulo); if (t && t.trim()) { window.MauriDash.rename(id, t.trim()); renderDashes(); } return; }
      window.MauriDash.openSaved(id);
    });
    function save() {
      if (!history.length) return;
      const arr = loadConvs();
      if (!convId) { convId = 'c' + Date.now().toString(36); sessionStorage.setItem(CUR_KEY, convId); }
      if (!platica) platica = nuevaClave();
      const first = history.find(m => m.role === 'user');
      const entry = { id: convId, platica, titulo: first ? first.text.slice(0, 80) : 'Conversación', fecha: new Date().toISOString(), history: history.slice(-40) };
      storeConvs([entry, ...arr.filter(c => c.id !== convId)]);
    }
    // lo que pidió el asistente: simulaciones (sim.js) y dashboards (dashboard.js), solo en esta pantalla
    // cuando sim.js termina de recalcular las dinamicas con el pedido simulado: que celdas cambiaron
    let pivotNotePending = false;
    window.addEventListener('mauri:sim-pivots', e => {
      if (!pivotNotePending || !window.MauriSim) return;
      const last = history[history.length - 1];
      if (!last || last.role !== 'assistant') return;
      pivotNotePending = false;
      const fmt = x => (x == null || x === '' ? '—' : String(x));
      const d = e.detail || {};
      const ch = window.MauriSim.pivotChanges();
      const lines = ['', `**Tablas dinámicas:** ${d.total || 0} celdas cambiaron${d.total ? ' (' + Object.entries(d.porHoja).map(([h, n]) => h + ': ' + n).join(', ') + ')' : ''}. Están marcadas en naranja; **Ver cambios** las lista todas.`];
      if (ch.length) {
        lines.push('', '| Tabla · celda | Fila · columna | Antes | Simulado |', '|---|---|---|---|');
        for (const m of ch.slice(0, 12)) lines.push(`| ${m.hoja}!${m.coord} | ${m.etiqueta || ''} | ${fmt(m.antes)} | **${fmt(m.despues)}** |`);
        if (ch.length > 12) lines.push('', `…y ${ch.length - 12} más en Ver cambios.`);
      }
      last.text += '\n' + lines.join('\n');
      save(); render();
    });
    function applyAgenteAcciones(acciones) {
      if (!acciones.length) return '';
      const fmt = x => (typeof x === 'number' ? x.toLocaleString('es-MX', { maximumFractionDigits: 2 }) : (x == null || x === '' ? '—' : String(x)));
      const out = [];
      for (const a of acciones) {
        if (a.tipo === 'dashboard' && window.MauriDash) {
          window.MauriDash.fromAgent(a.spec, a.reemplazar);
          out.push(`**Dashboard ${a.reemplazar ? 'actualizado' : 'abierto'}:** ${a.spec.titulo}. Queda guardado en esta PC (pestaña Dashboards) y se recalcula solo.`);
          continue;
        }
        if (!window.MauriSim) continue;
        if (a.tipo === 'restaurar') { setTimeout(() => window.MauriSim.restore(), 400); out.push('Volviendo a los datos reales…'); continue; }
        if (a.tipo !== 'simular') continue;
        const r = window.MauriSim.addStep({ wb: a.wb, label: a.label, ops: a.ops });
        const lines = [`**Simulación aplicada:** ${a.label}`];
        if (r.resumen.length) {
          lines.push('', '| Dato | Antes | Simulado |', '|---|---|---|');
          for (const x of r.resumen) lines.push(`| ${x.etiqueta} | ${fmt(x.antes)} | **${fmt(x.despues)}** |`);
        } else if (r.libroCerrado || a.wb !== WB_KEY) lines.push(`Lo de ${a.wb === 'rvp' ? 'Requerimiento Vs Proyeccion' : 'Reunion 123 (Req, Fal)'} se ve al abrir ese libro en esta pestaña.`);
        if (a.ops.some(op => window.SimOps && window.SimOps.isPedido(op))) {
          pivotNotePending = WB_KEY === 'rvp';
          lines.push('', WB_KEY === 'rvp' ? 'Las tablas dinámicas se están recalculando con el pedido simulado; las celdas que cambien saldrán en naranja.' : 'Las tablas dinámicas de Requerimiento Vs Proyeccion también incluyen el pedido simulado: ábrelo para verlas marcadas en naranja.');
        }
        for (const e of r.errores) lines.push(`⚠ ${e}`);
        out.push(lines.join('\n'));
      }
      return out.join('\n\n');
    }
    async function open() {
      panel.hidden = false;
      fab.classList.add('agente-open');
      render();
      input.focus();
      try { info = await (await fetch('/api/agente', { cache: 'no-store' })).json(); } catch (e) { info = null; }
      if (info && info.enabled === false && !history.length && tab === 'chat') msgs.innerHTML = '<div class="agente-empty">El asistente no está configurado (falta la clave de la API en el servidor).</div>';
    }
    const hide = () => { panel.hidden = true; fab.classList.remove('agente-open'); };
    fab.addEventListener('click', () => (panel.hidden ? open() : hide()));
    panel.querySelector('[data-close]').addEventListener('click', hide);
    panel.querySelector('[data-new]').addEventListener('click', () => { if (busy) return; convId = null; platica = null; sessionStorage.removeItem(CUR_KEY); history = []; tab = 'chat'; render(); input.focus(); });
    panel.querySelectorAll('[data-tab]').forEach(b => b.addEventListener('click', () => { tab = b.dataset.tab; render(); if (tab === 'chat') input.focus(); }));
    // que las teclas del chat no lleguen a la hoja
    panel.addEventListener('keydown', e => {
      e.stopPropagation();
      if (e.target === input && e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); form.requestSubmit(); }
      if (e.key === 'Escape') hide();
    });
    ['keyup', 'keypress', 'paste', 'copy', 'cut', 'mousedown'].forEach(t => panel.addEventListener(t, e => e.stopPropagation()));
    form.addEventListener('submit', async e => {
      e.preventDefault();
      const text = input.value.trim();
      if (!text || busy) return;
      history.push({ role: 'user', text });
      input.value = '';
      busy = true; render(); save();
      try {
        const openDash = window.MauriDash ? window.MauriDash.openSpec() : null;
        // la tabla dinámica abierta tal como se ve en esta PC (filtros propios, Corte Diario, simulación)
        let tabla = null;
        try { tabla = window.MauriPivot && window.MauriPivot.forAssistant ? window.MauriPivot.forAssistant(activeSheet) : null; }
        catch (err) { console.error('Asistente: no se pudo leer la tabla', err); }
        const response = await fetch('/api/agente', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ platica, messages: history.filter(m => !m.error).map(m => ({ role: m.role, text: m.text })), view: { libro: WB_KEY, hoja: activeSheet, simulacion: window.MauriSim ? window.MauriSim.steps().map(st => st.label) : [], dashboard: openDash ? openDash.spec : null, tabla } })
        });
        const data = await response.json().catch(() => ({}));
        if (!response.ok || data.error || !data.text) history.push({ role: 'assistant', text: data.error || 'No se pudo contestar.', error: true });
        else {
          // a simulation shows its before / after with the book it changes, even when another one is open
          await Promise.all([...new Set((data.acciones || []).filter(a => a.tipo === 'simular' && a.wb).map(a => a.wb))].map(k => loadBook(k).catch(() => null)));
          const extra = applyAgenteAcciones(data.acciones || []);
          history.push({ role: 'assistant', text: extra ? `${data.text}\n\n${extra}` : data.text });
        }
      } catch (err) {
        history.push({ role: 'assistant', text: 'No se pudo conectar con el servidor.', error: true });
      } finally {
        busy = false; save(); render(); input.focus();
      }
    });
  })();

  init();
})();
