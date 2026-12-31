// ============================================================================
// PLANEACION (server.js /api/planeacion, pantalla planeacion.html)
//   Junta lo que ya existe y no cambia ningún libro:
//     * pedidos (PegarData), corte y compra (Plan de cosecha): los mismos renglones que arma Append
//     * historial de POSCO (tabla posco_historial): de ahí sale lo sugerido
//   Sugerido: solo para semanas donde el cliente no tiene pedido firme ni estimado.
//     semanas de fecha fuerte -> mismas fechas del año pasado (364 días antes)
//     semanas normales        -> promedio de las últimas 4 semanas completas del historial
//   Lo que la gente cambia (Sí/No, cajas, volumen, pérdida) se guarda en planeacion_ajustes.
// ============================================================================
const A = require('./appendBuilder');
const CosechaCor = require('./cosechaCor');
const { clienteWholesale, esWholesale } = require('./clientesWholesale');

const COL = Object.fromEntries(A.HEADERS.map((h, i) => [h, i]));
const SEMANAS = 8;
const MAX_VER = 52; // hasta cuántas semanas adelante se puede ver (Desde / Hasta): un año, lo que cubre el historial
const DIA = 86400000;
const EXCEL0 = Date.UTC(1899, 11, 30) / DIA; // día 0 de Excel, contado en días desde 1970
const norm = v => String(v ?? '').replace(/\s+/g, ' ').trim();
const mayus = v => norm(v).toUpperCase();
const iso = d => new Date(d * DIA).toISOString().slice(0, 10);
const deIso = s => Math.round(Date.parse(`${s}T00:00:00Z`) / DIA);
const sabado = d => d - ((new Date(d * DIA).getUTCDay() + 1) % 7);
const semanaNum = d => A.planWeek(d - EXCEL0);
const hoyDia = () => { const h = new Date(); return Date.UTC(h.getFullYear(), h.getMonth(), h.getDate()) / DIA; };

// Cuentas que pueden estar ya dentro de otra: salen "por confirmar" para no contar doble
const DUDAS = {
  'GALLERIA #710165': '¿Ya va en #100052?', 'GALLERIA #100055': '¿Ya va en #100052?', 'GALLERIA #100058': '¿Ya va en #100052?',
  'GALLERIA #1623': '¿Va en el estimado de Kroger?'
};

// Fechas fuertes: semanas de producción (sábados) de San Valentín (3) y Día de las Madres (4)
function eventos(anio) {
  const v = sabado(Date.UTC(anio, 1, 14) / DIA + 1) - 7; // última semana que cierra (viernes) antes o el 14 de febrero
  const may1 = Date.UTC(anio, 4, 1) / DIA;
  const madres = may1 + ((7 - new Date(may1 * DIA).getUTCDay()) % 7) + 7; // 2o domingo de mayo
  const m = sabado(madres);
  return [
    { nombre: 'San Valentín', sats: [v - 14, v - 7, v] },
    { nombre: 'Día de las Madres', sats: [m - 21, m - 14, m - 7, m] }
  ];
}

// reparte un total entero de cajas según el peso de cada producto (los restos más grandes primero)
function repartir(pesos, total) {
  const suma = pesos.reduce((a, x) => a + x, 0);
  if (!suma || total <= 0) return pesos.map(() => 0);
  const q = pesos.map(p => p / suma * total);
  const out = q.map(Math.floor);
  let falta = total - out.reduce((a, x) => a + x, 0);
  for (const i of q.map((x, i) => i).sort((a, b) => (q[b] - out[b]) - (q[a] - out[a]) || a - b)) { if (falta <= 0) break; out[i]++; falta--; }
  return out;
}

// flor y color con las mismas reglas de Append (Productos y Flag)
function nombrador(reunion, cosecha, rvp) {
  const flag = A.flagLookup(reunion, rvp);
  const prod = A.productosOf(rvp);
  const names = A.productNames(reunion, cosecha, prod);
  const cache = new Map();
  const partir = (flor, p) => {
    const f = mayus(flor) || 'SIN CONSOLIDAR';
    const b = mayus(p).replace(/ ?X ?\d+$/, '').trim();
    return [f, !b || b === f ? 'SIN COLOR' : b.startsWith(`${f} `) ? b.slice(f.length + 1) : b];
  };
  const florDe = (flor123, general) => (prod && prod.flor.get(mayus(flor123))) || mayus(general);
  return {
    partir, florDe, flag,
    historial(flor, color, txr) {
      const k = `${flor}|${color}|${txr}`;
      if (!cache.has(k)) {
        const con = mayus(`${flor ?? ''} ${color ?? ''}`);
        const key = [mayus(`${flor ?? ''} ${color ?? ''}X ${txr ?? ''}`), con, mayus(flor)].find(x => names.has(x));
        const f123 = key ? names.get(key) : null;
        cache.set(k, partir(florDe(f123, flag(flor)), f123 || con));
      }
      return cache.get(k);
    }
  };
}

const clienteDe = (cust, no) => {
  const c = norm(cust);
  if (esWholesale(c)) return clienteWholesale(no); // el cliente real viene en el No.
  const m = /^GALLERIA FARMS$/i.test(c) && /^ESTIMADO (\d{3,6})\b/i.exec(norm(no)); // "ESTIMADO 2422 01022027" -> GALLERIA #2422
  return m ? `GALLERIA #${m[1]}` : c;
};

// ---- pedidos, corte y compra: [{ flor, color, sat, tipo F/E/C/B, cliente, tallos }]
function renglones(reunion, cosecha, rvp, nom, hoy) {
  const s0 = sabado(hoy);
  const porNumero = new Map(); // la compra solo trae el número de semana
  for (let i = 25; i >= -4; i--) porNumero.set(semanaNum(s0 + i * 7), s0 + i * 7);
  const out = [];
  for (const r of A.buildAppendRows(reunion, cosecha, rvp)) {
    const st = r[COL.STATUS], dist = r[COL.Distribuidor];
    const req = st === 'Requerimiento';
    if (!req && dist !== 'CORTE' && dist !== 'COMPRA') continue; // el inventario y el presupuesto no se cuentan
    const tallos = Number(req ? r[COL['Total de tallos 2']] : r[COL['Total Tallos 1']]) || 0;
    if (!tallos) continue;
    const [flor, color] = nom.partir(r[COL['Flor Productos']], r[COL['Flor 123']] || r[COL['Flor y Color']] || `${norm(r[COL.FLOR])} ${norm(r[COL['Flor Color']])}`);
    if (flor === 'TEMP RECORDER') continue;
    const f = r[COL['Fecha Produccion']];
    const sat = typeof f === 'number' ? sabado(Math.floor(f) + EXCEL0) : porNumero.get(r[COL['Semana Prod']]);
    if (sat === undefined) continue;
    out.push({ flor, color, sat, tallos, tipo: req ? (r[COL['Status orden (Formula)']] === 'ESTIMADO' ? 'E' : 'F') : dist === 'CORTE' ? 'C' : 'B',
      cliente: req ? clienteDe(r[COL['Cust Name']], r[COL['No.']]) : null });
  }
  return out;
}

// ---- cuánto bajó el corte entre lo que decía el plan 4 o 5 semanas antes y la pestaña de esa semana
function bajas(cosecha, nom, hoy) {
  const s0 = sabado(hoy);
  // también las pestañas ocultas (las de semanas viejas)
  const libro = { sheetOrder: Object.keys(cosecha.sheets), sheets: Object.fromEntries(Object.entries(cosecha.sheets).map(([n, s]) => [n, s.hidden ? { ...s, hidden: undefined } : s])) };
  const tabs = new Map(CosechaCor.cosechaSheets(libro).map(t => [Number((/(\d{4})\D*$/.exec(t.name.trim()) || [])[1]), t]));
  const leer = (yw, sat) => {
    const t = tabs.get(yw);
    const o = {};
    if (!t) return null;
    const n = semanaNum(sat);
    let hay = false;
    for (const r of A.tabProyeccionRows(t, nom.flag, null)) {
      if (r[COL.Distribuidor] !== 'CORTE' || r[COL['Semana Prod']] !== n) continue;
      hay = true;
      const f = nom.florDe(r[COL['Flor 123']], r[COL['Flor General (Formula)']]);
      o[f] = (o[f] || 0) + (Number(r[COL['Total Tallos 1']]) || 0);
    }
    return hay ? o : null;
  };
  const clave = sat => { const jue = new Date((sat + 5) * DIA); return (jue.getUTCFullYear() % 100) * 100 + semanaNum(sat); };
  const out = {}; const sems = [];
  for (const sat of [s0 - 14, s0 - 7, s0]) {
    const luego = leer(clave(sat), sat);
    const antes = leer(clave(sat - 35), sat) || leer(clave(sat - 28), sat);
    if (!luego || !antes) continue;
    sems.push(semanaNum(sat));
    for (const f of new Set([...Object.keys(antes), ...Object.keys(luego)])) { const x = out[f] || (out[f] = [0, 0]); x[0] += antes[f] || 0; x[1] += luego[f] || 0; }
  }
  return { sems, flor: Object.fromEntries(Object.entries(out).map(([f, [a, b]]) => [f, [Math.round(a), Math.round(b)]])) };
}

// ---- historial de unas semanas: sábado -> cliente -> producto -> { cajas, flores }
async function historial(pool, sats, tipos, nom) {
  const out = new Map();
  if (!sats.length) return out;
  const { rows } = await pool.query({ rowMode: 'array', values: [sats.map(iso), tipos], text: `
    SELECT cust_name, no_orden, descripcion, flor, flor_color, txr_orden, cajas, tallos, load_date::text, fecha_prod::text, sat::text
    FROM (SELECT *, d - ((extract(dow FROM d)::int + 1) % 7) AS sat
          FROM (SELECT *, CASE WHEN fecha_prod IS NULL OR abs(load_date - fecha_prod) > 30 THEN load_date - 2 ELSE fecha_prod END AS d
                FROM posco_historial WHERE tipo = ANY($2)) x) y
    WHERE sat = ANY($1::date[]) ORDER BY anio, fila` }); // d: si la fecha de producción está mal capturada (más de 30 días), carga - 2
  const ordenes = new Map();
  for (const [cust, no, desc, flor, color, txr, cajas, tallos, load, prod, sabadoIso] of rows) {
    const sat = deIso(sabadoIso);
    const cliente = clienteDe(cust, no), producto = norm(desc);
    const k = JSON.stringify([sat, cliente, producto, no, load, prod]);
    let o = ordenes.get(k);
    if (!o) ordenes.set(k, o = { sat, cliente, producto, porFlor: new Map(), flores: new Map() });
    // las cajas se repiten en cada flor del producto: se cuentan una vez (y sí se suman renglones repetidos)
    const kf = `${flor}|${color}`;
    o.porFlor.set(kf, (o.porFlor.get(kf) || 0) + (cajas || 0));
    if (tallos) {
      const [f, c] = nom.historial(flor, color, txr);
      if (f === 'TEMP RECORDER') continue;
      const q = JSON.stringify([f, c]);
      o.flores.set(q, (o.flores.get(q) || 0) + tallos);
    }
  }
  for (const o of ordenes.values()) {
    if (!o.flores.size) continue;
    const s = out.get(o.sat) || out.set(o.sat, new Map()).get(o.sat);
    const c = s.get(o.cliente) || s.set(o.cliente, new Map()).get(o.cliente);
    const p = c.get(o.producto) || c.set(o.producto, { cajas: 0, flores: new Map() }).get(o.producto);
    p.cajas += Math.max(0, ...o.porFlor.values());
    for (const [q, t] of o.flores) p.flores.set(q, (p.flores.get(q) || 0) + t);
  }
  return out;
}

let cacheLibros = { clave: null };

async function datos({ pool, libros, rev, base = 'auto', tipos = ['Pedido'], otra = [], comoAnio = [], hoy = hoyDia() }) {
  const clave = `${rev}|${hoy}`;
  if (cacheLibros.clave !== clave) {
    const { reunion, cosecha, rvp } = await libros();
    const nom = nombrador(reunion, cosecha, rvp);
    cacheLibros = { clave, nom, filas: renglones(reunion, cosecha, rvp, nom, hoy), bajas: bajas(cosecha, nom, hoy) };
  }
  const { nom, filas } = cacheLibros;
  const s0 = sabado(hoy);
  const anioDe = new Date(hoy * DIA).getUTCFullYear();
  const evs = [...eventos(anioDe), ...eventos(anioDe + 1)].filter(e => e.sats[e.sats.length - 1] > s0).slice(0, 2);
  const eventoDe = sat => [...eventos(anioDe), ...eventos(anioDe + 1), ...eventos(anioDe + 2)].find(e => e.sats.includes(sat)) || null;

  const sats = Array.from({ length: SEMANAS }, (_, i) => s0 + i * 7);
  for (const s of [...evs.flatMap(e => e.sats), ...otra.map(sabado)]) if (s > s0 && s < s0 + 7 * 60 && !sats.includes(s)) sats.push(s);

  const rango = (await pool.query("SELECT max(load_date)::text AS fin FROM posco_historial")).rows[0].fin;
  const finH = deIso(rango);
  // últimas 4 semanas completas que ya pasaron y que sí están en el historial
  let ult = s0 - 7;
  while (ult + 9 > finH) ult -= 7;
  const recientes = [ult - 21, ult - 14, ult - 7, ult];
  const conAnio = new Set(comoAnio.map(sabado)); // semanas agregadas a una fecha fuerte: también se comparan con el año pasado
  const semanas = sats.map(sat => {
    const ev = eventoDe(sat);
    return { sat, n: semanaNum(sat), ev: ev ? ev.nombre : null, evId: ev ? ev.sats[0] : null, base: sat === s0 ? null : base !== 'auto' ? base : ev || conAnio.has(sat) ? 'anio' : 'reciente' };
  });
  const pedir = new Set();
  for (const s of semanas) { if (s.base === 'anio') pedir.add(s.sat - 364); if (s.base === 'reciente') recientes.forEach(x => pedir.add(x)); }
  const [hist, ultimos] = await Promise.all([
    historial(pool, [...pedir], tipos, nom),
    pool.query({ rowMode: 'array', text: "SELECT cust_name, CASE WHEN upper(trim(cust_name)) = 'WHOLESALE' THEN no_orden END, max(load_date)::text FROM posco_historial WHERE tipo = 'Pedido' AND load_date <= $1 GROUP BY 1, 2", values: [iso(hoy)] })
  ]);

  const clientes = []; const idx = new Map();
  const cli = c => { if (c === null) return -1; if (!idx.has(c)) { idx.set(c, clientes.length); clientes.push({ nombre: c }); } return idx.get(c); };
  const wi = new Map(sats.map((s, i) => [s, i]));
  // pedidos por cliente y semana
  const tiene = new Map(); const futuro = new Set();
  const suma = new Map();
  for (const f of filas) {
    if (f.cliente && f.sat >= s0) futuro.add(f.cliente);
    if (!wi.has(f.sat)) continue;
    const k = JSON.stringify([f.flor, f.color, wi.get(f.sat), f.tipo, cli(f.cliente)]);
    suma.set(k, (suma.get(k) || 0) + f.tallos);
    if (f.cliente) { const q = `${f.cliente}|${f.sat}`; tiene.set(q, (tiene.get(q) || 0) + f.tallos); }
  }
  // base de cada semana: cliente -> producto -> { cajas (con decimales), flores (tallos) }
  const baseDe = s => {
    if (s.base === 'anio') return hist.get(s.sat - 364) || new Map();
    const out = new Map();
    for (const r of recientes) for (const [c, ps] of hist.get(r) || []) {
      const o = out.get(c) || out.set(c, new Map()).get(c);
      for (const [p, x] of ps) {
        const y = o.get(p) || o.set(p, { cajas: 0, flores: new Map() }).get(p);
        y.cajas += x.cajas / 4;
        for (const [q, t] of x.flores) y.flores.set(q, (y.flores.get(q) || 0) + t / 4);
      }
    }
    return out;
  };
  const tallosDe = ps => { let t = 0; for (const p of ps.values()) for (const x of p.flores.values()) t += x; return t; };
  const bases = new Map(); let rec = null;
  for (const s of semanas) if (s.base) bases.set(s.sat, s.base === 'reciente' ? (rec || (rec = baseDe(s))) : baseDe(s));

  // fecha fuerte: si el cliente ya pidió más en otra semana de la misma fecha, lo sugerido baja para no contar doble
  const tope = new Map();
  for (const id of new Set(semanas.filter(s => s.ev && s.base === 'anio').map(s => s.evId))) {
    const ws = semanas.filter(s => s.evId === id && s.base === 'anio');
    for (const c of new Set(ws.flatMap(s => [...bases.get(s.sat).keys()]))) {
      let h = 0, k = 0, e = 0;
      for (const s of ws) { const x = tallosDe(bases.get(s.sat).get(c) || new Map()), y = tiene.get(`${c}|${s.sat}`) || 0; h += x; k += y; if (!y) e += x; }
      if (e) tope.set(`${c}|${id}`, Math.min(1, Math.max(0, h - k) / e));
    }
  }

  const sug = []; const compro = []; const recetas = []; const recIdx = new Map();
  for (const s of semanas) {
    if (!s.base) continue;
    const i = wi.get(s.sat);
    for (const [c, ps] of bases.get(s.sat)) {
      const porFlor = {};
      for (const p of ps.values()) for (const [q, t] of p.flores) { const f = JSON.parse(q)[0]; porFlor[f] = (porFlor[f] || 0) + t; }
      const ci = cli(c);
      for (const f in porFlor) compro.push([ci, f, i, Math.round(porFlor[f])]);
      if (tiene.get(`${c}|${s.sat}`)) continue; // ya tiene pedido o estimado
      const z = s.ev && s.base === 'anio' ? tope.get(`${c}|${s.evId}`) ?? 1 : 1;
      const lista = [...ps].filter(([, x]) => x.cajas > 0);
      const cajas = repartir(lista.map(([, x]) => x.cajas), Math.round(lista.reduce((a, [, x]) => a + x.cajas, 0) * z));
      lista.forEach(([p, x], j) => {
        if (!cajas[j]) return;
        const receta = JSON.stringify([...x.flores].map(([q, t]) => [...JSON.parse(q), Math.round(t / x.cajas * 100) / 100]));
        if (!recIdx.has(receta)) { recIdx.set(receta, recetas.length); recetas.push(JSON.parse(receta)); }
        sug.push([ci, p, i, cajas[j], recIdx.get(receta), z < 1 ? 1 : 0]);
      });
    }
  }
  const ultimo = new Map();
  for (const [c, no, d] of ultimos.rows) { const n = esWholesale(c) ? clienteWholesale(no) : norm(c); if (!ultimo.has(n) || ultimo.get(n) < d) ultimo.set(n, d); }
  for (const c of clientes) {
    c.ult = ultimo.get(c.nombre) || null;
    c.activo = futuro.has(c.nombre) || (c.ult !== null && deIso(c.ult) >= hoy - 30);
    if (DUDAS[c.nombre]) c.duda = DUDAS[c.nombre];
  }
  return {
    maxVer: MAX_VER, hoy: iso(hoy), historialHasta: rango, recientes: recientes.map(semanaNum),
    semanas: semanas.map(s => ({ ...s, sat: iso(s.sat), evId: s.evId ? iso(s.evId) : null })), grid: SEMANAS,
    eventos: evs.map(e => ({ nombre: e.nombre, sats: e.sats.map(iso) })),
    filas: [...suma].map(([k, t]) => [...JSON.parse(k), Math.round(t * 100) / 100]),
    clientes, sug, recetas, compro, bajas: cacheLibros.bajas
  };
}

// ---- ajustes de la gente
const CLAVES = [
  [/^inc\|[^|]{1,120}\|\d{4}-\d\d-\d\d$/, v => typeof v === 'boolean'],
  [/^caj\|[^|]{1,120}\|\d{4}-\d\d-\d\d\|.{1,200}$/, v => Number.isInteger(v) && v >= 0 && v <= 99999],
  [/^vol\|\d{4}-\d\d-\d\d$/, v => Number.isFinite(v) && v >= 0 && v <= 300],
  [/^per(\|.{1,80})?$/, v => Number.isFinite(v) && v >= 0 && v <= 100]
];
async function prepararAjustes(pool) {
  await pool.query(`CREATE TABLE IF NOT EXISTS planeacion_ajustes (clave TEXT PRIMARY KEY, valor JSONB NOT NULL, cambiado TIMESTAMPTZ NOT NULL DEFAULT NOW())`);
}
async function leerAjustes(pool) {
  return Object.fromEntries((await pool.query('SELECT clave, valor FROM planeacion_ajustes')).rows.map(r => [r.clave, r.valor]));
}
// cambios: { clave: valor | null } (null = volver a lo automático)
async function guardarAjustes(pool, cambios) {
  const lista = Object.entries(cambios || {});
  if (!lista.length || lista.length > 500) throw new Error('Cambios inválidos');
  for (const [k, v] of lista) { const c = CLAVES.find(([re]) => re.test(k)); if (!c || (v !== null && !c[1](v))) throw new Error('Cambio inválido'); }
  const pone = lista.filter(([, v]) => v !== null), quita = lista.filter(([, v]) => v === null).map(([k]) => k);
  if (pone.length) {
    await pool.query(`INSERT INTO planeacion_ajustes (clave, valor) SELECT * FROM unnest($1::text[], $2::jsonb[])
      ON CONFLICT (clave) DO UPDATE SET valor = EXCLUDED.valor, cambiado = NOW()`, [pone.map(x => x[0]), pone.map(x => JSON.stringify(x[1]))]);
  }
  if (quita.length) await pool.query('DELETE FROM planeacion_ajustes WHERE clave = ANY($1)', [quita]);
}

module.exports = { MAX_VER, datos, eventos, repartir, sabado, iso, deIso, hoyDia, prepararAjustes, leerAjustes, guardarAjustes };
