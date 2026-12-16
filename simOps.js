// ============================================================================
// Recetas de simulación (las usan la página, sim.js, y el servidor, para el Append temporal):
// convierten un paso como "pedido de 1,000 MATRICARIA el 2027-01-09" en las celdas que hay que poner,
// buscando la fila / columna con los datos de ese momento (por eso se vuelven a resolver cuando
// llegan datos nuevos). No cambian nada: solo dicen qué celdas poner.
//   { tipo:'pedido', flor, color?, fecha, tallos, estimado? }        -> fila nueva en PegarData
//   { tipo:'reunion', flor, columna, fecha?, valor? | sumar? }        -> celda de la hoja Reunion
//   { tipo:'celdas', hoja, celdas:{ A1: valor } }                     -> celdas tal cual
// ============================================================================
(function (root) {
  const norm = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toUpperCase();
  const colToNum = col => { let n = 0; for (const ch of col) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
  const numToCol = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const v = (cells, coord) => (cells[coord] || {}).v;

  function toSerial(fecha) {
    if (typeof fecha === 'number') return fecha;
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(fecha || '').trim());
    if (!m) throw new Error(`Fecha no válida: "${fecha}" (usa AAAA-MM-DD)`);
    return Math.round((Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 86400000);
  }
  const serialToIso = s => new Date(Date.UTC(1899, 11, 30) + s * 86400000).toISOString().slice(0, 10);

  // hoja Reunion: bloques por fecha (fila 1 = fecha al inicio del bloque; fila 2 = Inv/Cor/Bot/Fecha/Req/Fal)
  function reunionLayout(book) {
    const sheet = book.sheets && book.sheets.Reunion;
    if (!sheet) throw new Error('No está la hoja Reunion');
    const c = sheet.cells || {};
    const blocks = new Map(); // serial -> { start, cols: { INV, COR, BOT, REQ, FAL } }
    const rows = new Map();   // FLOR normalizada -> fila (la primera)
    let maxCol = 0;
    for (const coord of Object.keys(c)) {
      const m = /^([A-Z]+)(\d+)$/.exec(coord);
      if (!m) continue;
      const r = +m[2];
      if (r === 1 && typeof c[coord].v === 'number' && c[coord].v > 40000) blocks.set(c[coord].v, { start: colToNum(m[1]) });
      if (m[1] === 'A' && r > 2) { const k = norm(c[coord].v); if (k && !rows.has(k)) rows.set(k, r); }
      maxCol = Math.max(maxCol, colToNum(m[1]));
    }
    const starts = [...blocks.values()].map(b => b.start).sort((a, b) => a - b);
    for (const b of blocks.values()) {
      const end = (starts.find(s => s > b.start) || maxCol + 1) - 1;
      b.cols = {};
      for (let col = b.start; col <= end; col++) {
        const h = norm(v(c, numToCol(col) + '2')).replace(/\./g, '').replace(/\s/g, '');
        const name = h.startsWith('INV') ? 'INV' : h;
        if (name && !b.cols[name]) b.cols[name] = numToCol(col);
      }
    }
    return { sheet, blocks, rows };
  }

  function findRow(layout, flor) {
    const r = layout.rows.get(norm(flor));
    if (!r) throw new Error(`No encontré "${flor}" en la columna A de Reunion`);
    return r;
  }

  // primera fila libre de PegarData dentro del rango que suman las fórmulas de Reunion
  function pegarDataRange(book) {
    const c = (book.sheets.Reunion || {}).cells || {};
    for (const coord of Object.keys(c)) {
      const f = c[coord].f;
      const m = f && /PegarData!\$N\$1:\$N\$(\d+)/.exec(f);
      if (m) return +m[1];
    }
    return null;
  }

  // -> [{ hoja, coord, valor }]
  function resolve(book, op) {
    if (!op || typeof op !== 'object') throw new Error('Paso vacío');
    if (op.tipo === 'celdas') {
      return Object.entries(op.celdas || {}).map(([coord, valor]) => ({ hoja: op.hoja, coord: String(coord).toUpperCase(), valor }));
    }
    if (op.tipo === 'pedido') {
      const pd = book.sheets && book.sheets.PegarData;
      if (!pd) throw new Error('No está la hoja PegarData (libro reunion)');
      const c = pd.cells || {};
      const tallos = Number(op.tallos);
      if (!Number.isFinite(tallos) || !tallos) throw new Error('Faltan los tallos del pedido');
      const fecha = toSerial(op.fecha);
      const want = norm(op.flor), wantColor = norm(op.color);
      if (!want) throw new Error('Falta la flor del pedido');
      // un pedido real de esa flor (y color) sirve de modelo para las columnas que no se dicen
      let model = null, free = null;
      const limit = pegarDataRange(book) || Infinity;
      let last = 1;
      for (const coord of Object.keys(c)) { const m = /^E(\d+)$/.exec(coord); if (m && String(c[coord].v ?? '').trim() !== '') last = Math.max(last, +m[1]); }
      for (let r = 2; r <= last; r++) {
        if (norm(v(c, 'E' + r)) !== want) continue;
        if (!model || (wantColor && norm(v(c, 'F' + r)) === wantColor && norm(v(c, 'F' + model)) !== wantColor)) model = r;
      }
      if (!model) {
        const lay = reunionLayout(book);
        if (!lay.rows.has(want)) throw new Error(`No encontré la flor "${op.flor}" en PegarData ni en Reunion`);
      }
      if (wantColor && model && norm(v(c, 'F' + model)) !== wantColor) {
        const colores = new Set();
        for (let r = 2; r <= last; r++) if (norm(v(c, 'E' + r)) === want) colores.add(String(v(c, 'F' + r) ?? '').trim());
        throw new Error(`No hay pedidos de ${op.flor} color "${op.color}". Colores que existen: ${[...colores].filter(Boolean).join(', ') || '(ninguno)'}`);
      }
      for (let r = last + 1; r <= Math.min(limit, last + 5000); r++) { if (String(v(c, 'E' + r) ?? '').trim() === '') { free = r; break; } }
      if (!free) throw new Error('PegarData no tiene filas libres dentro del rango que suma Reunion');
      const flor = model ? v(c, 'E' + model) : String(op.flor).toUpperCase();
      const color = wantColor ? v(c, 'F' + model) : (op.color ? String(op.color).toUpperCase() : (model ? v(c, 'F' + model) : ''));
      const etiqueta = op.estimado ? 'SIMULACION EST' : 'SIMULACION';
      const put = { A: 'SIMULACIÓN', B: 'SIMULACIÓN', C: etiqueta, E: flor, F: color, H: fecha, N: tallos, O: fecha, U: `${flor} ${color ?? ''}` };
      if (model) for (const col of ['D', 'G', 'P', 'Q', 'R']) { const x = v(c, col + model); if (x !== undefined) put[col] = x; }
      return Object.entries(put).map(([col, valor]) => ({ hoja: 'PegarData', coord: col + free, valor }));
    }
    if (op.tipo === 'reunion') {
      const lay = reunionLayout(book);
      const row = findRow(lay, op.flor);
      const col = norm(op.columna).replace(/\./g, '').replace(/\s/g, '');
      let letter;
      if (col === 'INV' && op.fecha == null) letter = 'B';
      else if (col === 'MIN') letter = 'C';
      else {
        if (op.fecha == null) throw new Error(`Para la columna ${op.columna} falta la fecha`);
        const serial = toSerial(op.fecha);
        const block = lay.blocks.get(serial);
        if (!block) throw new Error(`La fecha ${serialToIso(serial)} no está en la hoja Reunion. Fechas que hay: ${[...lay.blocks.keys()].sort().map(serialToIso).join(', ')}`);
        const name = col.startsWith('INV') ? 'INV' : col;
        letter = block.cols[name];
        if (!letter) throw new Error(`No hay columna "${op.columna}" en el bloque del ${serialToIso(serial)} (hay: ${Object.keys(block.cols).join(', ')})`);
      }
      const coord = letter + row;
      let valor;
      if (op.sumar != null) valor = (Number(v(lay.sheet.cells, coord)) || 0) + Number(op.sumar);
      else if (op.valor != null) valor = op.valor;
      else throw new Error('Falta "valor" o "sumar"');
      return [{ hoja: 'Reunion', coord, valor }];
    }
    throw new Error(`Tipo de paso desconocido: ${op.tipo}`);
  }

  // celdas de Reunion que conviene mirar antes / después (Req y Fal de esa flor en esa fecha)
  function watch(book, op) {
    try {
      if (op.tipo !== 'pedido' && op.tipo !== 'reunion') return [];
      const lay = reunionLayout(book);
      const row = lay.rows.get(norm(op.flor));
      if (!row) return [];
      const out = [];
      if (op.fecha != null) {
        const serial = toSerial(op.fecha);
        const b = lay.blocks.get(serial);
        if (b) for (const k of ['INV', 'COR', 'REQ', 'FAL']) if (b.cols[k]) out.push({ etiqueta: `${String(v(lay.sheet.cells, 'A' + row)).trim()} ${serialToIso(serial)} ${k === 'INV' ? 'Inv' : k[0] + k.slice(1).toLowerCase()}`, hoja: 'Reunion', coord: b.cols[k] + row });
      } else if (op.tipo === 'reunion') out.push({ etiqueta: `${String(v(lay.sheet.cells, 'A' + row)).trim()} ${op.columna}`, hoja: 'Reunion', coord: (norm(op.columna) === 'MIN' ? 'C' : 'B') + row });
      return out;
    } catch (e) { return []; }
  }

  const api = { resolve, watch, toSerial, serialToIso, norm };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.SimOps = api;
})(typeof window !== 'undefined' ? window : globalThis);
