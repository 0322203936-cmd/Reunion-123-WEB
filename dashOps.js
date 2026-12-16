// ============================================================================
// Dashboards del asistente: una "receta" (JSON) que dice qué calcular; la página la calcula con los
// datos de ese momento (sin costo de IA) y el servidor la usa para revisar lo que arma el asistente.
//   { titulo, widgets: [ { tipo: 'numero'|'tabla'|'barras'|'lineas'|'texto', titulo, libro, hoja,
//       filtros:[{columna,op,valor}], agrupar_por:[col], series_por?: col,
//       valores:[{columna, calculo:'suma'|'conteo'|'promedio'|'min'|'max', nombre?}],
//       orden?: 'etiqueta'|'valor_desc'|'valor_asc', limite?, ancho?: 1|2, texto? } ] }
// ============================================================================
(function (root) {
  const colToNum = col => { let n = 0; for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64); return n; };
  const numToCol = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const EPOCH = Date.UTC(1899, 11, 30);
  const serialToIso = n => new Date(EPOCH + Math.round(n) * 86400000).toISOString().slice(0, 10);
  const norm = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toUpperCase();
  const isDateFormat = nf => typeof nf === 'string' && /[dy]/i.test(nf) && !/0\.0|#/.test(nf);
  function shown(cell, header) {
    if (!cell || cell.v == null || cell.v === '') return null;
    const v = cell.v;
    if (typeof v === 'number' && v > 30000 && v < 80000 && ((cell.s && isDateFormat(cell.s.nf)) || /fecha|date/i.test(header || ''))) return serialToIso(v);
    if (typeof v === 'string') return v.replace(/\s+$/, '');
    return v;
  }
  function lastRow(sheet) {
    let max = 0;
    for (const k of Object.keys(sheet.cells || {})) { const m = /\d+$/.exec(k); if (m) { const r = +m[0]; if (r > max && sheet.cells[k] && sheet.cells[k].v != null && sheet.cells[k].v !== '') max = r; } }
    return max;
  }
  function lastCol(sheet) {
    let max = 0;
    for (const k of Object.keys(sheet.cells || {})) { const m = /^[A-Z]+/.exec(k); if (m) max = Math.max(max, colToNum(m[0])); }
    return max;
  }
  function headerRow(sheet, given) {
    if (given) return given;
    let best = 1, bestCount = -1;
    const cols = Math.min(lastCol(sheet), 200);
    for (let r = 1; r <= 6; r++) {
      let count = 0;
      for (let c = 1; c <= cols; c++) { const cell = sheet.cells[numToCol(c) + r]; if (cell && typeof cell.v === 'string' && cell.v.trim()) count++; }
      if (count > bestCount) { best = r; bestCount = count; }
    }
    return best;
  }
  function headersOf(sheet, hr) {
    const out = {};
    const cols = Math.min(lastCol(sheet), 300);
    for (let c = 1; c <= cols; c++) { const col = numToCol(c); const cell = sheet.cells[col + hr]; if (cell && cell.v != null && String(cell.v).trim()) out[col] = String(cell.v).trim(); }
    return out;
  }
  function resolveCol(ref, headers) {
    const s = String(ref || '').trim();
    if (/^[A-Z]{1,3}$/.test(s)) return s;
    const hits = Object.entries(headers).filter(([, h]) => norm(h) === norm(s));
    if (hits.length === 1) return hits[0][0];
    if (hits.length > 1) throw new Error(`La columna "${s}" se repite (${hits.map(h => h[0]).join(', ')}): usa la letra.`);
    throw new Error(`No existe la columna "${s}". Encabezados: ${Object.entries(headers).slice(0, 80).map(([c, h]) => `${c}=${h}`).join(', ')}`);
  }
  function matches(val, f) {
    const op = f.op || 'igual';
    const a = val == null ? '' : val;
    const b = f.valor;
    const numA = typeof a === 'number' ? a : (a !== '' && !isNaN(+a) ? +a : null);
    const numB = b !== '' && b != null && !isNaN(+b) ? +b : null;
    switch (op) {
      case 'igual': return numA != null && numB != null ? numA === numB : norm(a) === norm(b);
      case 'distinto': return numA != null && numB != null ? numA !== numB : norm(a) !== norm(b);
      case 'contiene': return norm(a).includes(norm(b));
      case 'en': return (Array.isArray(b) ? b : [b]).some(x => norm(a) === norm(x));
      case 'mayor': return numA != null && numB != null ? numA > numB : String(a) > String(b);
      case 'menor': return numA != null && numB != null ? numA < numB : String(a) < String(b);
      case 'vacio': return a === '' || a == null;
      case 'no_vacio': return !(a === '' || a == null);
      default: throw new Error(`Operador desconocido: ${op}`);
    }
  }
  const num = v => (typeof v === 'number' ? v : (v != null && v !== '' && !isNaN(+v) ? +v : null));
  function agg(calc) {
    const c = calc || 'suma';
    if (!['suma', 'conteo', 'promedio', 'min', 'max'].includes(c)) throw new Error(`Cálculo desconocido: ${c}`);
    return c;
  }
  function finish(a, calc) {
    if (calc === 'conteo') return a.n;
    if (calc === 'promedio') return a.k ? a.s / a.k : null;
    if (calc === 'min') return a.k ? a.min : null;
    if (calc === 'max') return a.k ? a.max : null;
    return a.s;
  }
  const newAcc = () => ({ s: 0, n: 0, k: 0, min: Infinity, max: -Infinity });
  function add(a, v) { a.n++; const x = num(v); if (x != null) { a.s += x; a.k++; if (x < a.min) a.min = x; if (x > a.max) a.max = x; } }
  const round = x => (x == null ? null : Math.round(x * 100) / 100);

  // sheetOf(libro, hoja) -> hoja (síncrono: quien llama la tiene ya cargada)
  function computeWidget(w, sheetOf) {
    const tipo = w.tipo;
    if (tipo === 'texto') return { tipo, titulo: w.titulo || '', texto: String(w.texto || '') };
    if (!['numero', 'tabla', 'barras', 'lineas'].includes(tipo)) throw new Error(`Tipo de widget desconocido: ${tipo}`);
    const sheet = sheetOf(w.libro, w.hoja);
    if (!sheet) throw new Error(`No existe la hoja "${w.hoja}" en el libro ${w.libro}`);
    const c = sheet.cells || {};
    const hr = headerRow(sheet, w.fila_encabezado);
    const headers = headersOf(sheet, hr);
    const last = lastRow(sheet);
    const val = (col, r) => shown(c[col + r], headers[col]);
    const filters = (w.filtros || []).map(f => ({ ...f, col: resolveCol(f.columna, headers) }));
    // "dif" (campo calculado de las tablas dinámicas del Append) = Total Tallos 1 - Total de tallos 2
    const difCols = () => [resolveCol('Total Tallos 1', headers), resolveCol('Total de tallos 2', headers)];
    const valores = (w.valores && w.valores.length ? w.valores : [{ calculo: 'conteo' }]).slice(0, 6).map(v => {
      const calc = agg(v.calculo || (v.columna ? 'suma' : 'conteo'));
      if (!v.columna) return { get: () => 1, calc, nombre: v.nombre || 'Filas' };
      if (norm(v.columna) === 'DIF' && !Object.values(headers).some(h => norm(h) === 'DIF')) {
        const [a, b] = difCols();
        return { get: r => (num(c[a + r] && c[a + r].v) || 0) - (num(c[b + r] && c[b + r].v) || 0), calc, nombre: v.nombre || 'dif' };
      }
      const col = resolveCol(v.columna, headers);
      return { get: r => c[col + r] && c[col + r].v, calc, nombre: v.nombre || headers[col] || v.columna };
    });
    const groupCols = (w.agrupar_por || []).slice(0, 3).map(x => resolveCol(x, headers));
    const seriesCol = w.series_por ? resolveCol(w.series_por, headers) : null;
    if (tipo === 'numero') {
      const accs = valores.map(newAcc);
      for (let r = hr + 1; r <= last; r++) {
        if (!filters.every(f => matches(val(f.col, r), f))) continue;
        valores.forEach((v, i) => add(accs[i], v.get(r)));
      }
      return { tipo, titulo: w.titulo || valores[0].nombre, valores: valores.map((v, i) => ({ nombre: v.nombre, valor: round(finish(accs[i], v.calc)) })) };
    }
    if ((tipo === 'barras' || tipo === 'lineas') && !groupCols.length) throw new Error('Las gráficas necesitan agrupar_por (el eje horizontal)');
    const groups = new Map(); // etiqueta -> { accs (por valor) | series Map }
    const seriesTotals = new Map();
    for (let r = hr + 1; r <= last; r++) {
      if (!filters.every(f => matches(val(f.col, r), f))) continue;
      const key = groupCols.map(col => { const v = val(col, r); return v == null ? '(vacío)' : String(v).trim(); }).join(' | ') || 'Total';
      let g = groups.get(key);
      if (!g) { g = { accs: valores.map(newAcc), series: new Map() }; groups.set(key, g); }
      if (seriesCol) {
        const sk = (() => { const v = val(seriesCol, r); return v == null ? '(vacío)' : String(v).trim(); })();
        let a = g.series.get(sk);
        if (!a) { a = newAcc(); g.series.set(sk, a); }
        const v0 = valores[0];
        const x = v0.get(r);
        add(a, x);
        seriesTotals.set(sk, (seriesTotals.get(sk) || 0) + Math.abs(num(x) || 0));
      } else valores.forEach((v, i) => add(g.accs[i], v.get(r)));
    }
    let series, rows;
    if (seriesCol) {
      // a lo más 8 series (las más grandes); el resto en "Otros"
      const ranked = [...seriesTotals.entries()].sort((a, b) => b[1] - a[1]).map(e => e[0]);
      const keep = ranked.length > 8 ? ranked.slice(0, 7) : ranked;
      const keepSorted = keep.slice().sort((a, b) => a.localeCompare(b, 'es', { numeric: true }));
      series = ranked.length > 8 ? [...keepSorted, 'Otros'] : keepSorted;
      rows = [...groups.entries()].map(([k, g]) => {
        const vals = keepSorted.map(s => (g.series.has(s) ? round(finish(g.series.get(s), valores[0].calc)) : 0));
        if (ranked.length > 8) { let o = 0; for (const [s, a] of g.series) if (!keep.includes(s)) o += finish(a, valores[0].calc) || 0; vals.push(round(o)); }
        return [k, ...vals];
      });
    } else {
      series = valores.map(v => v.nombre);
      rows = [...groups.entries()].map(([k, g]) => [k, ...valores.map((v, i) => round(finish(g.accs[i], v.calc)))]);
    }
    const total = row => row.slice(1).reduce((s, x) => s + (x || 0), 0);
    const orden = w.orden || (tipo === 'lineas' ? 'etiqueta' : 'etiqueta');
    if (orden === 'valor_desc') rows.sort((a, b) => total(b) - total(a));
    else if (orden === 'valor_asc') rows.sort((a, b) => total(a) - total(b));
    else {
      rows.sort((a, b) => String(a[0]).localeCompare(String(b[0]), 'es', { numeric: true }));
      // semanas que cruzan el año (50, 51, 52, 1, 2…): las del año que termina van primero
      const nums = rows.map(r => Number(r[0]));
      if (rows.length && nums.every(n => Number.isInteger(n) && n >= 1 && n <= 53) && Math.max(...nums) - Math.min(...nums) > 26) {
        const late = rows.filter(r => Number(r[0]) > 26), early = rows.filter(r => Number(r[0]) <= 26);
        rows = [...late, ...early];
      }
    }
    const limit = Math.min(Number(w.limite) || (tipo === 'tabla' ? 200 : 40), tipo === 'tabla' ? 300 : 60);
    const cut = rows.length > limit;
    rows = rows.slice(0, limit);
    const groupName = groupCols.map(col => headers[col] || col).join(' | ') || '';
    return { tipo, titulo: w.titulo || '', eje: groupName, series, filas: rows, recortado: cut ? `Solo ${limit} de ${groups.size}` : undefined };
  }

  function validateSpec(spec) {
    if (!spec || typeof spec !== 'object') throw new Error('Dashboard vacío');
    if (!Array.isArray(spec.widgets) || !spec.widgets.length) throw new Error('El dashboard no tiene widgets');
    if (spec.widgets.length > 12) throw new Error('Máximo 12 widgets');
  }

  const api = { computeWidget, validateSpec, headerRow, headersOf };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.DashOps = api;
})(typeof window !== 'undefined' ? window : globalThis);
