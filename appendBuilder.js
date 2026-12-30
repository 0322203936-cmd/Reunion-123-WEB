// ============================================================================
// REQUERIMIENTO VS PROYECCION - sheet "Append" (same columns as the Excel's Append1)
//   * Requerimiento: every order of Reunion's PegarData (Total de tallos 2 = Total Tallos)
//   * Proyeccion: Plan de cosecha's last tab (Total Tallos 1) + the week in progress from the previous
//     tab when the last one starts with next week (same rule as the Cor, cosechaCor.js): one row per captured day,
//     or per week when that week has no days captured. Distribuidor / Cust Name / No. = "CORTE"
//     ("COMPRA" for the rows whose Finca is COMPRA)
//   * Semana Prod = the week of Plan de cosecha (Sat..Fri, = WEEKNUM(date + 2, 21); e.g. 2027:
//     Fri 01-ene is still week 53, week 1 = Sat 02-ene..Fri 08-ene),
//     Semana Load = the ISO week of the Load Date (Mon..Sun, = WEEKNUM(date, 21)), the week the customers
//     (Galleria) use; pivot "Table Galleria" (server.js),
//     Status orden = ESTIMADO when No. contains "Est", Flor General = Flag!J:K lookup ("*FLOR*").
//     (dif = Total Tallos 1 - Total de tallos 2 is a calculated field of the pivot tables, as in the Excel)
// ============================================================================

const CosechaCor = require('./cosechaCor');

const HEADERS = ['STATUS', 'Distribuidor', 'Cust Name', 'No.', 'CATEGORIA', 'FLOR', 'Flor Color', 'Descripcion', 'Load Date',
  '#cajas', 'Prod', 'Term', '#Ramos', 'Ramos/Cajas', 'Total Tallos 1', 'Fecha Produccion', 'Caja', 'prioridad', 'Semana Prod',
  'Status orden (Formula)', 'Flor General (Formula)', 'Semana Load', 'Status orden', 'Flor General', 'Total de tallos 2',
  'Finca', 'Flor y Color', 'Flor 123', 'Grado', 'Flor Productos'];
// Flor Productos (after Grado, so no column moves): the flower of the row's product (Flor 123) in the rvp "Productos"
// sheet; without it, the same as Flor General (Formula). Only Probando groups by it, the other pivots keep Flor General
// Grado (last, so no column moves): Inventario / Inventario Viernes = column G (grado of POSCO's report);
// Proyeccion = Grado of Plan de cosecha; Requerimiento: empty (the orders bring no grade)
const COL = Object.fromEntries(HEADERS.map((h, i) => [h, i]));
const EPOCH = Date.UTC(1899, 11, 30);

const indexToCol = n => { let s = ''; while (n) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - 1 - r) / 26; } return s; };
const colToIndex = col => col.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const isNum = v => typeof v === 'number' && Number.isFinite(v);
const num = v => (isNum(v) ? v : (typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v)) ? Number(v) : 0));
const text = v => (v === undefined || v === null ? '' : String(v));
const upper = v => text(v).toUpperCase();

// Week of Plan de cosecha (weeks.js / cosechaCor.js): Saturday..Friday, the Saturday is the Monday of ISO week n minus 2,
// so a date belongs to the ISO week of date + 2 = Excel WEEKNUM(date + 2, 21). Unlike WEEKNUM(date, 16) the year
// boundary does not cut a week: 26-dic-2026..01-ene-2027 is all week 53 and week 1 of 2027 is 02-ene..08-ene.
function planWeek(serial) {
  if (!isNum(serial)) return null;
  const d = new Date(EPOCH + (Math.floor(serial) + 2) * 86400000);
  d.setUTCDate(d.getUTCDate() + 3 - ((d.getUTCDay() + 6) % 7)); // Thursday of that ISO week
  const jan1 = Date.UTC(d.getUTCFullYear(), 0, 1);
  return Math.floor((d.getTime() - jan1) / 86400000 / 7) + 1;
}
// ISO week (Monday..Sunday) = Excel WEEKNUM(date, 21): the Load Date week of the customers
function isoWeek(serial) { return isNum(serial) ? planWeek(serial - 2) : null; }

// Flag!J:K: the first "Palabra Clave" (J) that contains the flower name gives its "Resumen" (K).
// Requerimiento Vs Proyeccion has its own Flag (from its Excel); Reunion's is the fallback.
const squash = v => upper(v).replace(/\s+/g, ' ').trim();
function flagLookup(reunionBook, rvpBook) {
  const flag = (rvpBook && rvpBook.sheets && rvpBook.sheets.Flag) || reunionBook.sheets.Flag;
  const rows = [];
  if (flag) {
    let last = 1;
    for (const coord of Object.keys(flag.cells)) {
      const m = /^J(\d+)$/.exec(coord);
      if (m && Number(m[1]) > last) last = Number(m[1]);
    }
    for (let r = 1; r <= last; r++) {
      const raw = upper((flag.cells[`J${r}`] || {}).v);
      if (raw) rows.push([raw, text((flag.cells[`K${r}`] || {}).v), squash(raw)]);
    }
  }
  const cache = new Map();
  return flor => {
    const f = upper(flor);
    if (cache.has(f)) return cache.get(f);
    // first the key written exactly like it ("ROSA" of Plan de cosecha fell in MINI ROSA, that contains it and comes
    // before); then as always (the first key containing it); not found: again without the extra spaces ("SALAL " = "SALAL")
    const s = squash(flor);
    const hit = rows.find(([key]) => key === f) || rows.find(([key]) => key.includes(f)) || rows.find(row => row[2] === s) || rows.find(row => row[2].includes(s));
    const out = hit ? hit[1] : 'SIN CONSOLIDAR';
    cache.set(f, out);
    return out;
  };
}

// the Flor General names (column K of Flag) as they are written: squashed -> original
function flagGenerals(reunionBook, rvpBook) {
  const flag = (rvpBook && rvpBook.sheets && rvpBook.sheets.Flag) || reunionBook.sheets.Flag;
  const out = new Map();
  if (!flag) return out;
  for (const [coord, cell] of Object.entries(flag.cells)) {
    if (/^K\d+$/.test(coord) && text(cell.v).trim()) out.set(squash(cell.v), text(cell.v));
  }
  return out;
}

function lastRowOf(cells, col) {
  let last = 0;
  const re = new RegExp(`^${col}(\\d+)$`);
  for (const coord of Object.keys(cells)) {
    const m = re.exec(coord);
    if (m && Number(m[1]) > last && text(cells[coord].v) !== '') last = Number(m[1]);
  }
  return last;
}

// "MATRICARIA YELLOWX 5" -> "MATRICARIA YELLOW": a Flor 123 without its pack
const florYColor = flor123 => text(flor123).replace(/\s*X\s*\d+\s*$/i, '').replace(/\s+/g, ' ').trim().toUpperCase() || null;

// Product names (Flor 123) known by Plan de cosecha and Reunion: normalized name -> name to show
const normName = v => text(v).replace(/\s+/g, ' ').trim().toUpperCase();
// With the rvp "Productos" sheet (prod, productosOf), its list takes the place of the Reunion tab's, and each
// "También se escribe" spelling finds its product too
function productNames(reunionBook, cosechaBook, prod = null) {
  const names = new Map();
  const reu = reunionBook.sheets.Reunion;
  if (prod) {
    for (const [key, name] of prod.names) names.set(key, name);
    for (const [key, name] of prod.alias) if (!names.has(key)) names.set(key, name);
  } else if (reu) {
    const last = lastRowOf(reu.cells, 'A');
    for (let r = 3; r <= last; r++) {
      const n = text((reu.cells[`A${r}`] || {}).v).trim();
      if (n) names.set(normName(n), n);
    }
  }
  const found = cosechaBook && CosechaCor.lastCosechaSheet(cosechaBook);
  const cw = found && CosechaCor.currentWeekSource(cosechaBook, found);
  for (const tab of [found, cw && cw.found]) {
    if (!tab) continue;
    const last = lastRowOf(tab.sheet.cells, tab.florCol);
    for (let r = 5; r <= last; r++) {
      const n = text((tab.sheet.cells[`${tab.florCol}${r}`] || {}).v).trim();
      if (n && (tab === found || !names.has(normName(n)))) names.set(normName(n), n);
    }
  }
  return names;
}

// rvp "Productos" sheet (server.js ensureProductosSheet): A Producto, B Flor, C Min, D También se escribe
// (several spellings separated by commas). null while the sheet does not exist (then the Reunion tab and Flag)
function productosOf(rvpBook) {
  const sheet = rvpBook && rvpBook.sheets && rvpBook.sheets.Productos;
  if (!sheet) return null;
  const c = sheet.cells;
  const out = { names: new Map(), flor: new Map(), min: {}, alias: new Map() };
  const last = lastRowOf(c, 'A');
  for (let r = 2; r <= last; r++) {
    const name = text((c[`A${r}`] || {}).v).replace(/\s+/g, ' ').trim();
    if (!name) continue;
    const key = normName(name);
    if (out.names.has(key)) continue;
    out.names.set(key, name);
    const flor = squash((c[`B${r}`] || {}).v);
    if (flor) out.flor.set(key, flor);
    const min = num((c[`C${r}`] || {}).v);
    if (min) out.min[squash(name)] = min;
    for (const a of text((c[`D${r}`] || {}).v).split(',')) if (normName(a)) out.alias.set(normName(a), name);
  }
  return out;
}

function requerimientoRows(reunionBook, flagOf, products) {
  const sheet = reunionBook.sheets.PegarData;
  if (!sheet) return [];
  const c = sheet.cells;
  const v = (col, r) => (c[`${col}${r}`] || {}).v;
  const out = [];
  const last = lastRowOf(c, 'E');
  for (let r = 2; r <= last; r++) {
    const flor = v('E', r);
    if (text(flor).trim() === '') continue;
    const row = new Array(HEADERS.length).fill(null);
    row[COL.STATUS] = 'Requerimiento';
    row[COL.Distribuidor] = v('A', r) ?? null;
    row[COL['Cust Name']] = v('B', r) ?? null;
    row[COL['No.']] = v('C', r) ?? null;
    row[COL.CATEGORIA] = v('D', r) ?? null;
    row[COL.FLOR] = flor;
    row[COL['Flor Color']] = v('F', r) ?? null;
    row[COL.Descripcion] = v('G', r) ?? null;
    row[COL['Load Date']] = v('H', r) ?? null;
    row[COL['#cajas']] = v('I', r) ?? null;
    row[COL.Prod] = v('J', r) ?? null;
    row[COL.Term] = v('K', r) ?? null;
    row[COL['#Ramos']] = v('L', r) ?? null;
    row[COL['Ramos/Cajas']] = v('M', r) ?? null;
    row[COL['Fecha Produccion']] = v('O', r) ?? null;
    row[COL.Caja] = v('P', r) ?? null;
    row[COL.prioridad] = v('Q', r) ?? null;
    row[COL['Semana Prod']] = planWeek(v('O', r));
    row[COL['Status orden (Formula)']] = /est/i.test(text(v('C', r))) ? 'ESTIMADO' : 'FIRME';
    row[COL['Flor General (Formula)']] = flagOf(flor);
    row[COL['Semana Load']] = isoWeek(v('H', r));
    row[COL['Total de tallos 2']] = num(v('N', r));
    // Flor 123 of the order, as Reunion's Req finds it: pack name (FLOR Color X TxR2, TxR2 = txr_orden),
    // then FLOR Color, then FLOR
    const pack = normName(`${text(flor)} ${text(v('F', r))}X ${text(v('R', r))}`);
    const withColor = normName(`${text(flor)} ${text(v('F', r))}`);
    const plain = normName(flor);
    const key = [pack, withColor, plain].find(k => products.has(k));
    row[COL['Flor 123']] = key ? products.get(key) : null;
    // middle level (all the packs of a flower + color): from its Flor 123 like the CORTE rows, so both land
    // on the same line (e.g. MALELUCA orders come as "MALELUCA | GREEN" but the product is "MALELUCA")
    row[COL['Flor y Color']] = key ? florYColor(products.get(key)) : (withColor || null);
    out.push(row);
  }
  return out;
}

function proyeccionRows(cosechaBook, flagOf) {
  const found = CosechaCor.lastCosechaSheet(cosechaBook);
  if (!found) return [];
  const rows = tabProyeccionRows(found, flagOf, null);
  // the week in progress, when the last tab doesn't have it yet: only that week, from the tab that has it
  const cw = CosechaCor.currentWeekSource(cosechaBook, found);
  if (cw) rows.push(...tabProyeccionRows(cw.found, flagOf, Math.min(...cw.dates)));
  return rows;
}

// CORTE rows of one tab; onlySat: only the week that starts that Saturday (serial)
function tabProyeccionRows(found, flagOf, onlySat) {
  const { name, sheet, florCol } = found;
  const c = sheet.cells;
  const v = (col, r) => (c[`${col}${r}`] || {}).v;
  const head = {};
  const weekCols = [];
  for (const [coord, cell] of Object.entries(c)) {
    const m = /^([A-Z]+)4$/.exec(coord);
    if (!m) continue;
    const h = upper(cell.v).trim();
    if (h === 'FLOR' && !head.flor) head.flor = m[1];
    else if (h === 'COLOR' && !head.color) head.color = m[1];
    else if (h === 'FINCA' && !head.finca) head.finca = m[1];
    else if (h === 'VARIEDAD' && !head.variedad) head.variedad = m[1];
    else if (h === 'GRADO' && !head.grado) head.grado = m[1];
    if (!cell.f && Number.isInteger(cell.v) && cell.v >= 1 && cell.v <= 53) weekCols.push({ col: m[1], week: cell.v });
  }
  weekCols.sort((a, b) => colToIndex(a.col) - colToIndex(b.col));
  const yw = /(\d{2})(\d{2})\D*$/.exec(name.trim());
  const year = yw ? 2000 + Number(yw[1]) : new Date().getFullYear();
  const sheetWeek = yw ? Number(yw[2]) : 1;
  const groups = (sheet.weekDays && sheet.weekDays.groups) || {};
  const out = [];
  const last = lastRowOf(c, florCol);
  for (let r = 5; r <= last; r++) {
    const flor123 = text(v(florCol, r)).trim();
    if (!flor123) continue;
    const flor = head.flor ? v(head.flor, r) : flor123;
    // rows of finca COMPRA (bought flower) are labeled COMPRA instead of CORTE; everything else stays the same
    const label = head.finca && upper(v(head.finca, r)).trim() === 'COMPRA' ? 'COMPRA' : 'CORTE';
    const base = () => {
      const row = new Array(HEADERS.length).fill(null);
      row[COL.STATUS] = 'Proyeccion';
      row[COL.Distribuidor] = label;
      row[COL['Cust Name']] = label;
      row[COL['No.']] = label;
      row[COL.FLOR] = flor;
      row[COL['Flor Color']] = head.color ? v(head.color, r) ?? null : null;
      // the line's COLOR of Plan de cosecha (e.g. ASTER FUJIMI → PURPLE), so an opened CORTE says what it is
      row[COL.Descripcion] = (head.color && text(v(head.color, r)).trim().toUpperCase()) || label;
      row[COL['Status orden (Formula)']] = 'FIRME';
      row[COL['Flor General (Formula)']] = flagOf(flor);
      row[COL['Total de tallos 2']] = 0;
      row[COL.Finca] = head.finca ? v(head.finca, r) ?? null : null;
      row[COL['Flor 123']] = flor123;
      row[COL['Flor y Color']] = florYColor(flor123);
      // not in Append: only for the TD sheet of Plan de cosecha (server.js)
      row.extra = { VARIEDAD: head.variedad ? v(head.variedad, r) ?? null : null, Grado: head.grado ? v(head.grado, r) ?? null : null };
      row[COL.Grado] = text(row.extra.Grado).trim() || null;
      return row;
    };
    for (const w of weekCols) {
      const y = w.week < sheetWeek - 26 ? year + 1 : year;
      if (onlySat !== null && saturdaySerial(y, w.week) !== onlySat) continue;
      const g = groups[w.col];
      const days = g && Array.isArray(g.cols) ? g.cols.map(col => num(v(col, r))) : [];
      if (days.some(x => x)) {
        // captured by day: one row per day with its production date
        const sat = saturdaySerial(y, w.week);
        days.forEach((qty, i) => {
          if (!qty) return;
          const row = base();
          row[COL['Total Tallos 1']] = qty;
          row[COL['Fecha Produccion']] = sat + i;
          row[COL['Semana Prod']] = w.week;
          out.push(row);
        });
      } else {
        const qty = num(v(w.col, r));
        if (!qty) continue;
        const row = base();
        row[COL['Total Tallos 1']] = qty;
        row[COL['Semana Prod']] = w.week;
        out.push(row);
      }
    }
  }
  return out;
}

// year and week of Plan de cosecha (Sat..Fri) of a date serial, e.g. Fri 01-ene-2027 -> [2026, 53]
function planYearWeek(serial) {
  const d = new Date(EPOCH + (Math.floor(serial) + 2) * 86400000);
  d.setUTCDate(d.getUTCDate() + 3 - ((d.getUTCDay() + 6) % 7));
  return [d.getUTCFullYear(), planWeek(serial)];
}

// PRESUPUESTO rows (their SharePoint Excel, sheet PPTO, presupuesto.js) where a flower has NO CORTE that week:
// - homolog: [[PPTO name, Reunion flower]] of the hidden sheet "Homologacion PPTO"; a blank flower = not used
// - the Reunion flower gives its Flor General: an existing Flor General as is, else the same Flag as the CORTE
//   rows; not found -> again with one word less ("SUNFLOWER BLACK EYE" -> ... -> "SUNFLOWER"), so a name
//   written ahead of a future split lands on today's Flor General and follows it once Flag has it
// - no CORTE / COMPRA of that Flor General in that week (Semana Prod) -> the budget of that week goes in
// - only from this week up to the last week the orders (PegarData) reach, so it moves with them
//   (looked for at most PRESUPUESTO_MAX_WEEKS ahead; week numbers repeat after a year)
const PRESUPUESTO_MAX_WEEKS = 26;
function presupuestoRows(ppto, homolog, flagOf, flagNames, corteRows, reqRows, today = todaySerial()) {
  if (!ppto || !Array.isArray(ppto.flores) || !homolog || !homolog.length) return [];
  const byName = new Map(ppto.flores.map(f => [squash(f.name), f]));
  const resolve = name => {
    const words = squash(name).split(' ');
    for (let n = words.length; n >= 1; n--) {
      const cand = words.slice(0, n).join(' ');
      if (flagNames.has(cand)) return flagNames.get(cand);
      const hit = flagOf(cand);
      if (hit && hit !== 'SIN CONSOLIDAR') return hit;
    }
    return name;
  };
  const withCorte = new Set(corteRows.map(r => `${squash(r[COL['Flor General (Formula)']])}|${r[COL['Semana Prod']]}`));
  const reqWeeks = new Set(reqRows.map(r => r[COL['Semana Prod']]).filter(w => w != null));
  const weeks = [];
  for (let i = 0; i < PRESUPUESTO_MAX_WEEKS; i++) {
    const [y, w] = planYearWeek(today + 7 * i);
    weeks.push({ key: `${y}-${w}`, week: w, sat: saturdaySerial(y, w) });
  }
  let lastIdx = -1;
  weeks.forEach((wk, i) => { if (reqWeeks.has(wk.week)) lastIdx = i; });
  weeks.length = lastIdx + 1;
  const out = [];
  for (const [pptoName, flor] of homolog) {
    const f = byName.get(squash(pptoName));
    if (!f || !text(flor).trim()) continue;
    const general = resolve(flor);
    for (const wk of weeks) {
      const qty = f.weeks[wk.key];
      if (!qty || withCorte.has(`${squash(general)}|${wk.week}`)) continue;
      const row = new Array(HEADERS.length).fill(null);
      row[COL.STATUS] = 'Proyeccion';
      row[COL.Distribuidor] = 'PRESUPUESTO';
      row[COL['Cust Name']] = 'PRESUPUESTO';
      row[COL['No.']] = 'PRESUPUESTO';
      row[COL.FLOR] = text(flor).trim();
      row[COL.Descripcion] = f.name;
      row[COL['Total Tallos 1']] = qty;
      row[COL['Fecha Produccion']] = wk.sat;
      row[COL['Semana Prod']] = wk.week;
      row[COL['Status orden (Formula)']] = 'FIRME';
      row[COL['Flor General (Formula)']] = general;
      row[COL['Total de tallos 2']] = 0;
      row[COL['Flor 123']] = f.name;
      row[COL['Flor y Color']] = florYColor(f.name);
      out.push(row);
    }
  }
  return out;
}

// Saturday that opens week `week` of `year` (same calendar as Plan de cosecha)
function saturdaySerial(year, week) {
  const jan4 = Date.UTC(year, 0, 4);
  const dow = (new Date(jan4).getUTCDay() + 6) % 7;
  const monday = jan4 - dow * 86400000 + (week - 1) * 7 * 86400000;
  return Math.round((monday - 2 * 86400000 - EPOCH) / 86400000);
}

// Today's date in Tijuana as an Excel serial
function todaySerial() {
  const parts = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Tijuana', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
  const [y, m, d] = parts.split('-').map(Number);
  return Math.round((Date.UTC(y, m - 1, d) - EPOCH) / 86400000);
}
function serialOfIso(iso) {
  const parts = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Tijuana', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(iso));
  const [y, m, d] = parts.split('-').map(Number);
  return Math.round((Date.UTC(y, m - 1, d) - EPOCH) / 86400000);
}

// Inventario (Reunion): stock already cut (STATUS "Inventario", Total Tallos 1) counts in the week and on the day the inventory was taken
// (the week, Sat..Fri, of the day "Actualizar Inventario" ran; today if it was never run)
// sheetName / label: "Inventario" -> INVENTARIO, "Inventario Viernes" -> INVENTARIO VIERNES (same rules)
function inventarioRows(reunionBook, flagOf, products, sheetName = 'Inventario', label = 'INVENTARIO') {
  const sheet = reunionBook.sheets[sheetName];
  if (!sheet) return [];
  const c = sheet.cells;
  const v = (col, r) => (c[`${col}${r}`] || {}).v;
  let day = sheet.updatedAt ? serialOfIso(sheet.updatedAt) : todaySerial();
  // Inventario Viernes taken on a Friday (last day of the Sat..Fri week) is the stock to start the next
  // week: it counts on the following Saturday. Any other day it keeps its own date. Inventario stays as is.
  if (label === 'INVENTARIO VIERNES' && ((day % 7) + 7) % 7 === 6) day += 1; // serial % 7: 0 = Sat, 6 = Fri
  const week = planWeek(day);
  const out = [];
  const last = lastRowOf(c, 'A');
  for (let r = 2; r <= last; r++) {
    const flor = v('A', r);
    const qty = num(v('E', r));
    if (text(flor).trim() === '' || !qty) continue;
    const color = v('B', r);
    const pack = normName(`${text(flor)} ${text(color)}X ${text(v('D', r))}`);
    const withColor = normName(`${text(flor)} ${text(color)}`);
    const key = [pack, withColor, normName(flor)].find(k => products.has(k));
    const row = new Array(HEADERS.length).fill(null);
    row[COL.STATUS] = sheetName;
    row[COL.Distribuidor] = label;
    row[COL['Cust Name']] = label;
    row[COL['No.']] = label;
    row[COL.FLOR] = flor;
    row[COL['Flor Color']] = color ?? null;
    row[COL.Descripcion] = `A${label}`;
    row[COL['Total Tallos 1']] = qty;
    row[COL['Semana Prod']] = week;
    // both inventories carry the day they were taken, so they show in "Weeks x FechaProduccion Dias"
    row[COL['Fecha Produccion']] = day;
    row[COL['Status orden (Formula)']] = 'FIRME';
    row[COL['Flor General (Formula)']] = flagOf(flor);
    row[COL['Total de tallos 2']] = 0;
    row[COL['Flor 123']] = key ? products.get(key) : null;
    row[COL['Flor y Color']] = key ? florYColor(products.get(key)) : (withColor || null);
    row[COL.Grado] = text(v('G', r)).trim() || null;
    out.push(row);
  }
  return out;
}

// extras.presupuesto = { ppto, homolog } (server.js): adds the PRESUPUESTO rows
function buildAppendRows(reunionBook, cosechaBook, rvpBook, extras = {}) {
  const flagOf = flagLookup(reunionBook, rvpBook);
  const prod = productosOf(rvpBook);
  const products = productNames(reunionBook, cosechaBook, prod);
  const corte = proyeccionRows(cosechaBook, flagOf);
  const req = requerimientoRows(reunionBook, flagOf, products);
  const pre = extras.presupuesto
    ? presupuestoRows(extras.presupuesto.ppto, extras.presupuesto.homolog, flagOf, flagGenerals(reunionBook, rvpBook), corte, req)
    : [];
  const rows = [
    ...corte,
    ...pre,
    ...inventarioRows(reunionBook, flagOf, products),
    ...inventarioRows(reunionBook, flagOf, products, 'Inventario Viernes', 'INVENTARIO VIERNES'),
    ...req
  ];
  for (const row of rows) {
    // a cut / purchase line of Plan de cosecha whose "product + COLOR" is a product of the sheet goes to it
    // (e.g. ASTER FUJIMI + PURPLE -> ASTER FUJIMI PURPLE, where its inventory and orders are)
    if (prod && row[COL.STATUS] === 'Proyeccion') {
      const withColor = normName(`${text(row[COL['Flor 123']])} ${text(row[COL['Flor Color']])}`);
      if (withColor !== normName(row[COL['Flor 123']]) && prod.names.has(withColor)) {
        row[COL['Flor 123']] = prod.names.get(withColor);
        row[COL['Flor y Color']] = florYColor(row[COL['Flor 123']]);
      }
    }
    // trimmed (Flag has e.g. "EUCALYPTUS "), so a product of the sheet and one left to Flag land on one flower
    row[COL['Flor Productos']] = (prod && prod.flor.get(normName(row[COL['Flor 123']]))) || squash(row[COL['Flor General (Formula)']]) || null;
  }
  return rows;
}

// Products the "Productos" sheet does not have yet, to add them by themselves (server.js addNewProductos):
// - an order (PegarData) or inventory row (Inventario, Inventario Viernes) whose flower finds none of the 3 levels
//   (FLOR Color X tallos, FLOR Color, FLOR): new product FLOR Color (without the tallos, so its orders and its
//   inventory, whatever their pack, land on the same line), flower guessed with Flag
// - a product of Plan de cosecha (its cuts already have a line) that is not in the sheet, so its Min can be typed
// [] while the sheet does not exist
function productosNuevos(reunionBook, cosechaBook, rvpBook) {
  const prod = productosOf(rvpBook);
  if (!prod) return [];
  const flagOf = flagLookup(reunionBook, rvpBook);
  const products = productNames(reunionBook, cosechaBook, prod);
  const out = new Map();
  const add = (name, flor, origen) => {
    const key = normName(name);
    if (!key || prod.names.has(key) || prod.alias.has(key) || out.has(key)) return;
    const f = text(flagOf(flor)).trim();
    out.set(key, { producto: key, flor: f === 'SIN CONSOLIDAR' ? '' : f, origen });
  };
  for (const [key, name] of products) if (!prod.names.has(key) && !prod.alias.has(key)) add(name, name, 'Plan de cosecha');
  const scan = (sheetName, florCol, colorCol, tallosCol, qtyCol, first, origen) => {
    const sheet = reunionBook.sheets[sheetName];
    if (!sheet) return;
    const c = sheet.cells;
    const v = (col, r) => (c[`${col}${r}`] || {}).v;
    const last = lastRowOf(c, florCol);
    for (let r = first; r <= last; r++) {
      const flor = v(florCol, r);
      if (text(flor).trim() === '' || (qtyCol && !num(v(qtyCol, r)))) continue;
      const color = v(colorCol, r);
      const keys = [normName(`${text(flor)} ${text(color)}X ${text(v(tallosCol, r))}`), normName(`${text(flor)} ${text(color)}`), normName(flor)];
      if (keys.some(k => products.has(k)) || out.has(keys[1])) continue;
      add(keys[1], flor, origen);
    }
  };
  scan('PegarData', 'E', 'F', 'R', null, 2, 'Pedidos');
  scan('Inventario', 'A', 'B', 'D', 'E', 2, 'Inventario');
  scan('Inventario Viernes', 'A', 'B', 'D', 'E', 2, 'Inventario');
  return [...out.values()];
}

// "Productos" sheet of rvp, first fill: the same product list Probando uses today (Reunion tab col A, then
// Plan de cosecha), Min from Reunion col C, and the flower each product falls under today (the most common
// Flor General of its Append rows; with no rows, the longest known flower its name starts with)
function productosSeed(reunionBook, cosechaBook, rvpBook) {
  const products = productNames(reunionBook, cosechaBook);
  const mins = reunionMins(reunionBook);
  const reu = new Set();
  const sheet = reunionBook.sheets.Reunion;
  if (sheet) for (const [coord, cell] of Object.entries(sheet.cells)) {
    const m = /^A(\d+)$/.exec(coord);
    if (m && Number(m[1]) >= 3 && text(cell.v).trim()) reu.add(normName(cell.v));
  }
  const counts = new Map();
  const flowers = new Set();
  // the flowers of Flag (K) too, for products with no rows today
  const flag = (rvpBook && rvpBook.sheets && rvpBook.sheets.Flag) || reunionBook.sheets.Flag;
  if (flag) for (const [coord, cell] of Object.entries(flag.cells)) if (/^K\d+$/.test(coord) && text(cell.v).trim()) flowers.add(squash(cell.v));
  for (const row of buildAppendRows(reunionBook, cosechaBook, rvpBook)) {
    const fg = text(row[COL['Flor General (Formula)']]).trim();
    if (!fg || fg === 'SIN CONSOLIDAR') continue;
    flowers.add(fg.toUpperCase());
    const p = normName(row[COL['Flor 123']]);
    if (!p) continue;
    if (!counts.has(p)) counts.set(p, new Map());
    counts.get(p).set(fg, (counts.get(p).get(fg) || 0) + 1);
  }
  const byLength = [...flowers].sort((a, b) => b.length - a.length);
  return [...products].map(([key, name]) => {
    const c = counts.get(key);
    const flor = c ? [...c].sort((a, b) => b[1] - a[1])[0][0] : (byLength.find(f => key === f || key.startsWith(`${f} `)) || '');
    return { producto: name.replace(/\s+/g, ' ').trim(), flor, min: mins[squash(name)] || 0, origen: reu.has(key) ? 'Reunion' : 'Plan de cosecha' };
  });
}

const HEAD_STYLE = { bold: true, bg: '#1f4e78', color: '#ffffff', align: 'center', border: { top: true, right: true, bottom: true, left: true } };
const DATE_COLS = new Set([COL['Load Date'], COL['Fecha Produccion']]);

// Formula columns of the order rows (like the Excel's table columns). {r} is the row.
// If someone edits one of these formulas in the sheet, the new formula is used for the whole column.
const DEFAULT_FORMULAS = {
  'Semana Prod': '=WEEKNUM(P{r}+2,21)',
  'Status orden (Formula)': '=IF(ISNUMBER(SEARCH("Est***",D{r})),"ESTIMADO","FIRME")',
  'Semana Load': '=WEEKNUM(I{r},21)'
};
// the previous defaults (Excel weeks WEEKNUM 16; Semana Load Sat..Fri until 2026-11-25): not an edit by hand,
// they become the new default
const OLD_DEFAULTS = { 'Semana Prod': ['=WEEKNUM(P{r},16)'], 'Semana Load': ['=WEEKNUM(I{r},16)', '=WEEKNUM(I{r}+2,21)'] };
const isOldDefault = (h, f) => (OLD_DEFAULTS[h] || []).includes(f);
function formulaTemplates(prevSheet) {
  const out = { ...DEFAULT_FORMULAS, ...((prevSheet && prevSheet.formulaTemplates) || {}) };
  for (const h of Object.keys(OLD_DEFAULTS)) if (isOldDefault(h, out[h])) out[h] = DEFAULT_FORMULAS[h];
  if (!prevSheet || !prevSheet.cells) return out;
  for (const header of Object.keys(DEFAULT_FORMULAS)) {
    const col = indexToCol(COL[header] + 1);
    const re = new RegExp(`^${col}(\\d+)$`);
    for (const [coord, cell] of Object.entries(prevSheet.cells)) {
      const m = re.exec(coord);
      if (!m || !cell.f) continue;
      const r = m[1];
      const tmpl = cell.f.replace(new RegExp(`(\\$?[A-Z]{1,3})${r}(?!\\d)`, 'g'), '$1{r}');
      if (isOldDefault(header, tmpl)) break; // an old default, not an edit
      if (tmpl !== out[header]) { out[header] = tmpl; break; } // edited by hand
    }
  }
  return out;
}

// Reunion's "Min" (column C, stock kept aside) by flower name (A, spaces squashed), e.g. { MATRICARIA: 10000 }:
// the "Probando" pivot (pivot.js, REUNION_PIVOTS) takes it off today's inventory, like Reunion's Inv.Dispo
function reunionMins(reunionBook) {
  const sheet = reunionBook && reunionBook.sheets && reunionBook.sheets.Reunion;
  const out = {};
  if (!sheet) return out;
  for (const [coord, cell] of Object.entries(sheet.cells)) {
    const m = /^C(\d+)$/.exec(coord);
    if (!m || Number(m[1]) < 3 || !isNum(cell.v) || !cell.v) continue;
    const name = squash((sheet.cells[`A${m[1]}`] || {}).v);
    if (name && !(name in out)) out[name] = cell.v;
  }
  return out;
}

function buildAppendSheet(reunionBook, cosechaBook, rvpBook, extras = {}) {
  const rows = buildAppendRows(reunionBook, cosechaBook, rvpBook, extras);
  if (typeof extras.editRows === 'function') extras.editRows(rows, COL); // simulación (/api/simular): filas extra, nunca se guarda
  const prev = rvpBook && rvpBook.sheets && rvpBook.sheets.Append;
  const templates = formulaTemplates(prev);
  const formulaCols = new Map(Object.keys(DEFAULT_FORMULAS).map(h => [COL[h], h]));
  const cells = {};
  HEADERS.forEach((h, i) => { cells[`${indexToCol(i + 1)}1`] = { v: h, s: HEAD_STYLE }; });
  rows.forEach((row, ri) => {
    const r = ri + 2;
    const isReq = row[COL.STATUS] === 'Requerimiento';
    row.forEach((val, ci) => {
      const header = formulaCols.get(ci);
      if (isReq && header) {
        // order rows carry the formula (its value is filled in for the default one; a changed one is recalculated)
        const f = templates[header].replace(/\{r\}/g, r);
        cells[`${indexToCol(ci + 1)}${r}`] = { f, v: templates[header] === DEFAULT_FORMULAS[header] ? (val ?? '') : '' };
        return;
      }
      if (val === null || val === undefined || val === '') return;
      const cell = { v: val };
      if (DATE_COLS.has(ci) && isNum(val)) cell.s = { nf: 'mm-dd-yy' };
      cells[`${indexToCol(ci + 1)}${r}`] = cell;
    });
  });
  const lastCol = indexToCol(HEADERS.length);
  const colWidths = {};
  HEADERS.forEach((h, i) => { colWidths[indexToCol(i + 1)] = Math.max(10, Math.min(28, h.length + 3)); });
  Object.assign(colWidths, { B: 24, C: 26, G: 30, H: 30, U: 22 });
  return {
    sheet: {
      maxRow: rows.length + 30,
      maxCol: HEADERS.length + 2,
      colWidths,
      rowHeights: {},
      merges: [],
      freeze: { rows: 1, cols: 0 },
      filters: [{ ref: `A1:${lastCol}${rows.length + 1}`, columns: {} }],
      cells,
      formulaTemplates: templates,
      reunionMin: (productosOf(rvpBook) || {}).min || reunionMins(reunionBook), // Min: Productos sheet, else Reunion col C
      generated: 'Se arma sola desde PegarData (Reunion) y la última pestaña de Plan de cosecha'
    },
    count: rows.length
  };
}

// only the CORTE rows of Plan de cosecha (sheet TD<week> of Plan de cosecha, server.js)
// the week in progress may come from the previous tab: its flower lines take Flor / Color / Variedad / Grado
// of the last tab (so a flower is one line, as in the last tab)
function buildCorteRows(reunionBook, cosechaBook, rvpBook) {
  const flagOf = flagLookup(reunionBook, rvpBook);
  const found = CosechaCor.lastCosechaSheet(cosechaBook);
  if (!found) return [];
  const rows = tabProyeccionRows(found, flagOf, null);
  const key = row => upper(row[COL['Flor 123']]).replace(/\s+/g, ' ').trim();
  const info = new Map();
  for (const row of rows) if (!info.has(key(row))) info.set(key(row), row);
  const cw = CosechaCor.currentWeekSource(cosechaBook, found);
  if (cw) {
    for (const row of tabProyeccionRows(cw.found, flagOf, Math.min(...cw.dates))) {
      const same = info.get(key(row));
      if (same) {
        for (const h of ['FLOR', 'Flor Color', 'Flor 123', 'Flor General (Formula)']) row[COL[h]] = same[COL[h]];
        row.extra = { ...same.extra };
      }
      rows.push(row);
    }
  }
  return rows;
}

module.exports = { flagLookup, productosOf, productNames, tabProyeccionRows, buildAppendSheet, buildAppendRows, presupuestoRows, buildCorteRows, productosSeed, productosNuevos, HEADERS, planWeek, isoWeek };
