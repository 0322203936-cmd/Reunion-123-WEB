// ============================================================================
// Recetas de simulación (las usan la página, sim.js, y el servidor, para el Append temporal):
// convierten un paso como "pedido de 1,000 MATRICARIA el 2027-01-09" en las celdas que hay que poner,
// buscando la fila / columna con los datos de ese momento (por eso se vuelven a resolver cuando
// llegan datos nuevos). No cambian nada: solo dicen qué celdas poner.
//   { tipo:'pedido', flor, color?, fecha|semana, tallos, estimado? } -> fila nueva en PegarData
//   { tipo:'bouquet', descripcion, cajas, fecha|semana, estimado? }  -> las filas de un pedido real con esa
//                                                                       Descripcion, con esas cajas (tallos por caja igual)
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

  // Semana Prod del Append (appendBuilder.planWeek): semana ISO de fecha + 2 -> semanas de sábado a viernes
  function planWeek(serial) {
    const d = new Date(Date.UTC(1899, 11, 30) + (serial + 2) * 86400000);
    const day = d.getUTCDay() || 7;
    d.setUTCDate(d.getUTCDate() + 4 - day);
    const y0 = Date.UTC(d.getUTCFullYear(), 0, 1);
    return Math.ceil(((d - y0) / 86400000 + 1) / 7);
  }
  // lunes de la próxima semana con ese número (de hace 2 meses en adelante)
  function semanaToSerial(semana) {
    const w = Number(semana);
    if (!Number.isInteger(w) || w < 1 || w > 53) throw new Error(`Semana no válida: "${semana}"`);
    const now = new Date();
    const today = toSerial(`${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`);
    for (let s = today - 60; s < today + 400; s++) if (new Date(Date.UTC(1899, 11, 30) + s * 86400000).getUTCDay() === 1 && planWeek(s) === w) return s;
    throw new Error(`No encontré la semana ${semana}`);
  }
  // fecha del paso: "fecha" o "semana" (preferida = la fecha que usan los pedidos reales de esa semana)
  function fechaOf(op, preferida) {
    if (op.fecha != null && op.fecha !== '') return toSerial(op.fecha);
    if (op.semana != null && op.semana !== '') {
      if (typeof preferida === 'number' && planWeek(preferida) === Number(op.semana)) return preferida;
      return semanaToSerial(op.semana);
    }
    throw new Error('Falta la fecha o la semana');
  }
  const lastRowOf = c => { let last = 1; for (const coord of Object.keys(c)) { const m = /^E(\d+)$/.exec(coord); if (m && String(c[coord].v ?? '').trim() !== '') last = Math.max(last, +m[1]); } return last; };
  function freeRows(book, c, last, n) {
    const limit = pegarDataRange(book) || Infinity;
    const out = [];
    for (let r = last + 1; r <= Math.min(limit, last + 5000) && out.length < n; r++) if (String(v(c, 'E' + r) ?? '').trim() === '') out.push(r);
    if (out.length < n) throw new Error('PegarData no tiene filas libres dentro del rango que suma Reunion');
    return out;
  }

  // bouquet: un pedido real con esa Descripcion (columna G) da la receta (flores y tallos por caja)
  function bouquetPlan(book, op) {
    const pd = book.sheets && book.sheets.PegarData;
    if (!pd) throw new Error('No está la hoja PegarData (libro reunion)');
    const c = pd.cells || {};
    const want = norm(op.descripcion);
    if (!want) throw new Error('Falta la descripción del bouquet (columna Descripcion, ej. BQ WILD MIX GF)');
    const cajas = Number(op.cajas);
    if (!Number.isFinite(cajas) || cajas <= 0) throw new Error('Faltan las cajas del bouquet');
    const last = lastRowOf(c);
    const groups = new Map(); // No. de pedido -> filas
    for (let r = 2; r <= last; r++) {
      if (norm(v(c, 'G' + r)) !== want) continue;
      const k = String(v(c, 'C' + r) ?? '');
      if (!groups.has(k)) groups.set(k, []);
      groups.get(k).push(r);
    }
    if (!groups.size) {
      const words = want.split(' ').filter(w => w.length >= 3 && w !== 'BQ');
      const similar = new Set();
      for (let r = 2; r <= last && similar.size < 12; r++) { const g = norm(v(c, 'G' + r)); if (g && words.some(w => g.includes(w))) similar.add(g); }
      throw new Error(`No encontré pedidos con Descripcion "${op.descripcion}". Parecidas: ${[...similar].join(', ') || '(ninguna)'}`);
    }
    const target = op.fecha != null && op.fecha !== '' ? toSerial(op.fecha) : null;
    const wk = op.semana != null && op.semana !== '' ? Number(op.semana) : null;
    const fechaGrupo = rows => Number(v(c, 'O' + rows[0])) || 0;
    const list = [...groups.entries()];
    const same = list.filter(([, rows]) => (target != null ? fechaGrupo(rows) === target : wk != null && planWeek(fechaGrupo(rows)) === wk));
    const [pedido, rows] = (same.length ? same : list).sort((a, b) => fechaGrupo(b[1]) - fechaGrupo(a[1]))[0];
    const fecha = fechaOf(op, fechaGrupo(rows));
    return { c, last, cajas, fecha, pedido, rows };
  }

  function bouquetComponents(plan) {
    const { c, cajas, rows } = plan;
    return rows.map(r => {
      const cajasModelo = Number(v(c, 'I' + r)) || 0;
      if (!cajasModelo) throw new Error(`El pedido modelo (fila ${r} de PegarData) no tiene #cajas`);
      return { r, flor: v(c, 'E' + r), color: v(c, 'F' + r), tallos: Math.round((Number(v(c, 'N' + r)) || 0) / cajasModelo * cajas) };
    });
  }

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
      const fecha = fechaOf(op);
      const want = norm(op.flor), wantColor = norm(op.color);
      if (!want) throw new Error('Falta la flor del pedido');
      // un pedido real de esa flor (y color) sirve de modelo para las columnas que no se dicen
      let model = null;
      const last = lastRowOf(c);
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
      const [free] = freeRows(book, c, last, 1);
      const flor = model ? v(c, 'E' + model) : String(op.flor).toUpperCase();
      const color = wantColor ? v(c, 'F' + model) : (op.color ? String(op.color).toUpperCase() : (model ? v(c, 'F' + model) : ''));
      const etiqueta = op.estimado ? 'SIMULACION EST' : 'SIMULACION';
      const put = { A: 'SIMULACIÓN', B: 'SIMULACIÓN', C: etiqueta, E: flor, F: color, H: fecha, N: tallos, O: fecha, U: `${flor} ${color ?? ''}` };
      if (model) for (const col of ['D', 'G', 'P', 'Q', 'R']) { const x = v(c, col + model); if (x !== undefined) put[col] = x; }
      return Object.entries(put).map(([col, valor]) => ({ hoja: 'PegarData', coord: col + free, valor }));
    }
    if (op.tipo === 'bouquet') {
      // las filas del pedido modelo, copiadas con las cajas, la fecha y los tallos nuevos
      const plan = bouquetPlan(book, op);
      const { c, fecha, cajas } = plan;
      const comps = bouquetComponents(plan);
      const free = freeRows(book, c, plan.last, comps.length);
      const out = [];
      comps.forEach((comp, i) => {
        const r = comp.r, row = free[i];
        const put = {};
        for (const col of 'ABDEFGMPQR') { const x = v(c, col + r); if (x !== undefined) put[col] = x; }
        const o = Number(v(c, 'O' + r)), h = Number(v(c, 'H' + r));
        put.C = op.estimado ? 'SIMULACION EST' : 'SIMULACION';
        put.H = Number.isFinite(o) && Number.isFinite(h) && o && h ? fecha + (h - o) : fecha;
        put.O = fecha;
        put.I = cajas;
        put.J = cajas;
        put.K = 0;
        put.L = Math.round(cajas * (Number(v(c, 'M' + r)) || 0));
        put.N = comp.tallos;
        put.U = `${comp.flor ?? ''} ${comp.color ?? ''}`;
        for (const [col, valor] of Object.entries(put)) out.push({ hoja: 'PegarData', coord: col + row, valor });
      });
      return out;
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
      if (op.tipo === 'bouquet') {
        // Req y Fal de cada flor del bouquet en esa fecha
        const plan = bouquetPlan(book, op);
        const fecha = serialToIso(plan.fecha);
        const out = [];
        for (const comp of bouquetComponents(plan)) for (const w of watch(book, { tipo: 'pedido', flor: comp.flor, fecha, soloReqFal: true })) if (!out.some(x => x.coord === w.coord)) out.push(w);
        return out;
      }
      if (op.tipo !== 'pedido' && op.tipo !== 'reunion') return [];
      const lay = reunionLayout(book);
      const row = lay.rows.get(norm(op.flor));
      if (!row) return [];
      const out = [];
      let serial = null;
      try { serial = fechaOf(op); } catch (e) { serial = null; }
      if (serial != null) {
        const b = lay.blocks.get(serial);
        if (b) for (const k of op.soloReqFal ? ['REQ', 'FAL'] : ['INV', 'COR', 'REQ', 'FAL']) if (b.cols[k]) out.push({ etiqueta: `${String(v(lay.sheet.cells, 'A' + row)).trim()} ${serialToIso(serial)} ${k === 'INV' ? 'Inv' : k[0] + k.slice(1).toLowerCase()}`, hoja: 'Reunion', coord: b.cols[k] + row });
      } else if (op.tipo === 'reunion') out.push({ etiqueta: `${String(v(lay.sheet.cells, 'A' + row)).trim()} ${op.columna}`, hoja: 'Reunion', coord: (norm(op.columna) === 'MIN' ? 'C' : 'B') + row });
      return out;
    } catch (e) { return []; }
  }

  // lo que hará un bouquet (para que el asistente lo explique)
  function describeBouquet(book, op) {
    const plan = bouquetPlan(book, op);
    const comps = bouquetComponents(plan);
    return { pedidoModelo: plan.pedido, fecha: serialToIso(plan.fecha), semana: planWeek(plan.fecha), cajas: plan.cajas,
      flores: comps.map(x => ({ flor: String(x.flor ?? '').trim(), color: String(x.color ?? '').trim(), tallos: x.tallos })),
      totalTallos: comps.reduce((s, x) => s + x.tallos, 0) };
  }
  // pasos que agregan filas a PegarData (entran al Append de las tablas dinámicas)
  const isPedido = op => !!op && (op.tipo === 'pedido' || op.tipo === 'bouquet' || (op.tipo === 'celdas' && op.hoja === 'PegarData'));

  const api = { resolve, watch, toSerial, serialToIso, norm, planWeek, describeBouquet, isPedido };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.SimOps = api;
})(typeof window !== 'undefined' ? window : globalThis);
