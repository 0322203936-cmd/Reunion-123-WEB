'use strict';
// ============================================================================
// PLAN PARA LOS FALTANTES (herramienta "plan_faltantes" del asistente, agente.js)
//   Solo hace cuentas con las filas de la hoja Append (rvp); no guarda ni cambia nada.
//   * Oferta = CORTE + COMPRA + INVENTARIO. PRESUPUESTO no se usa (decisión de la empresa, 2026-12-29) e
//     INVENTARIO VIERNES tampoco, para no contar dos veces el inventario.
//   * La semana actual cuenta desde hoy (como el Corte Diario); las semanas pasadas no cuentan.
//   * Un faltante se cubre en este orden:
//       1) lo que sobra (corte / inventario) de la semana anterior
//       2) mover la compra que sobra de las 3 semanas anteriores (no la de la semana actual)
//       3) receta: 1 tallo menos por ramo en bouquets mixtos, por flor que sobra y que ESE cliente ya usa,
//          sin tocar lo que esa flor necesita la semana siguiente; follaje solo por follaje; en cajas completas
//       4) comprar el resto; con los pedidos estimados de puro esa flor para bajar la compra
//   * Lo que un plan usa ya no está para el siguiente.
// ============================================================================
const norm = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toUpperCase();
const round = n => Math.round(n);
const FOLLAJE = /^(EUCALYPTUS|SILVER DOLLAR|MALELUCA|MYRTLE|SNE?AK MYRTLE|ROSEMARY|PARVULA|PINO|OLIVO|GREGGII|SALAL|RUSCUS|PIÑONERO)\b/;
const MOVER_COMPRA_SEMANAS = 3;
const RECETA_MIN_POR_RAMO = 3; // con menos de 3 tallos por ramo no se quita ninguno
const RECETA_MIN_TALLOS = 200; // cambios más chicos no valen la pena
const MAX_SUSTITUTOS = 3;
const MAX_RECETAS = 5;
const EN_INGLES = { GIRASOL: 'SUNFLOWER', CLAVEL: 'CARNATION', ROMERO: 'ROSEMARY', EUCALIPTO: 'EUCALYPTUS', MANZANILLA: 'MATRICARIA', PERRITO: 'SNAPDRAGON' };

// semanas en orden desde la actual (53 -> 1): 0 = la actual; negativo = ya pasó
function distancia(semana, actual) {
  let d = semana - actual;
  if (d < -26) d += actual > 52 ? 53 : 52;
  else if (d > 26) d -= 52;
  return d;
}

function filasDe(sheet) {
  const c = (sheet && sheet.cells) || {};
  const col = {};
  for (const k of Object.keys(c)) { const m = /^([A-Z]+)1$/.exec(k); if (m && c[k].v != null) col[String(c[k].v).trim()] = m[1]; }
  for (const h of ['STATUS', 'Distribuidor', 'Semana Prod', 'Flor General (Formula)', 'Total Tallos 1', 'Total de tallos 2']) if (!col[h]) throw new Error(`Append no tiene la columna ${h}`);
  const out = [];
  for (const k of Object.keys(c)) {
    const m = /^A(\d+)$/.exec(k);
    if (!m || m[1] === '1') continue;
    const v = h => (col[h] && c[col[h] + m[1]] ? c[col[h] + m[1]].v : undefined);
    const dist = norm(v('Distribuidor'));
    if (dist === 'PRESUPUESTO' || dist === 'INVENTARIO VIERNES') continue;
    const pedido = norm(v('STATUS')) === 'REQUERIMIENTO';
    out.push({
      pedido, origen: pedido ? null : dist, semana: Number(v('Semana Prod')), fecha: Number(v('Fecha Produccion')) || null,
      general: norm(v('Flor General (Formula)')), flor: norm(v('FLOR')), color: norm(v('Flor Color')),
      producto: norm(v('Flor y Color')) || norm(`${v('FLOR') || ''} ${v('Flor Color') || ''}`),
      tallos: Number(v(pedido ? 'Total de tallos 2' : 'Total Tallos 1')) || 0,
      cliente: String(v('Cust Name') || '').trim(), orden: String(v('No.') || '').trim(), descripcion: String(v('Descripcion') || '').trim(),
      estimado: norm(v('Status orden (Formula)')) === 'ESTIMADO', carga: v('Load Date') || '',
      ramos: Number(v('#Ramos')) || 0, porCaja: Number(v('Ramos/Cajas')) || 0
    });
  }
  return out;
}

const suma = (m, k, n) => m.set(k, (m.get(k) || 0) + n);
const enOrden = m => [...m.entries()].sort((a, b) => b[1] - a[1]);

// { semanaActual, hoy (serial), flor?, semana?, cuantos?, para_simular? (agrega los pasos para la herramienta simular) }
function planear(sheet, opts) {
  const actual = opts.semanaActual;
  const filas = filasDe(sheet).filter(f => {
    if (!Number.isFinite(f.semana) || !f.semana || !f.general) return false;
    f.d = f.origen === 'INVENTARIO' ? 0 : distancia(f.semana, actual); // el inventario es lo que hay hoy, aunque se bajó antes
    if (f.origen === 'INVENTARIO') return true;
    return f.d > 0 || (f.d === 0 && (!f.fecha || f.fecha >= opts.hoy));
  });
  const semanaDe = new Map(filas.filter(f => f.origen !== 'INVENTARIO').map(f => [f.d, f.semana]));
  semanaDe.set(0, actual);
  const hasta = origen => filas.reduce((m, f) => (f.origen === origen && f.tallos > 0 ? Math.max(m, f.d) : m), -1);
  const finCorte = hasta('CORTE'), finCompra = hasta('COMPRA');
  const fin = Math.max(finCorte, finCompra);

  // por flor general y semana: oferta, pedidos y dif por color
  const datos = new Map();
  const nuevo = () => ({ corte: 0, compra: 0, inventario: 0, firme: 0, estimado: 0, colores: new Map() });
  const de = (g, d) => { const k = `${g}|${d}`; if (!datos.has(k)) datos.set(k, nuevo()); return datos.get(k); };
  for (const f of filas) {
    const x = de(f.general, f.d);
    if (f.pedido) x[f.estimado ? 'estimado' : 'firme'] += f.tallos;
    else x[f.origen === 'COMPRA' ? 'compra' : f.origen === 'INVENTARIO' ? 'inventario' : 'corte'] += f.tallos;
    suma(x.colores, f.producto, f.pedido ? -f.tallos : f.tallos);
  }
  for (const x of datos.values()) x.dif = x.corte + x.compra + x.inventario - x.firme - x.estimado;
  const hay = (g, d) => datos.get(`${g}|${d}`);
  const generales = [...new Set(filas.map(f => f.general))];

  // la flor pedida: nombre de la flor general, de la flor o de su producto
  let flores = null;
  if (opts.flor) {
    const q = norm(opts.flor).replace(/^(GIRASOL|CLAVEL)ES\b/, '$1').replace(/^[A-Z]+/, w => EN_INGLES[w] || w);
    flores = generales.filter(g => g === q);
    if (!flores.length) flores = [...new Set(filas.filter(f => f.flor === q || f.producto === q).map(f => f.general))];
    if (!flores.length) flores = generales.filter(g => g.includes(q) || q.includes(g));
    if (!flores.length) throw new Error(`No encontré la flor "${opts.flor}". Flores: ${generales.sort().join(', ')}`);
  }
  let dPedida = null;
  if (opts.semana != null && opts.semana !== '') {
    dPedida = distancia(Number(opts.semana), actual);
    if (!semanaDe.has(dPedida)) throw new Error(`No hay datos de la semana ${opts.semana} de hoy en adelante`);
  }

  const faltan = [];
  const sinCapturar = new Map();
  for (const g of generales) {
    for (const [d, semana] of semanaDe) {
      const x = hay(g, d);
      if (!x || x.dif >= 0) continue;
      if (d > fin) { suma(sinCapturar, semana, x.firme + x.estimado); continue; }
      faltan.push({ g, d, semana, falta: -x.dif });
    }
  }
  faltan.sort((a, b) => b.falta - a.falta);

  // --- sobrantes de corte/inventario y de compra que quedan libres por flor y semana ---
  const libre = new Map(); // `${g}|${d}` -> { flor, compra }
  const libreDe = (g, d) => {
    const k = `${g}|${d}`;
    if (!libre.has(k)) {
      const x = hay(g, d), s = x ? Math.max(0, x.dif) : 0, compra = x ? Math.min(s, x.compra) : 0;
      libre.set(k, { compra, flor: s - compra });
    }
    return libre.get(k);
  };
  // toma de semanas anteriores; regresa los pasos y lo que quedó sin cubrir
  function deAntes(g, d, falta) {
    const pasa = [], mueve = [];
    if (d > 0) {
      const l = libreDe(g, d - 1);
      // la compra que sobra en la semana actual ya llega: pasa como flor, no se "mueve"
      const n = Math.min(falta, l.flor + (d - 1 === 0 ? l.compra : 0));
      if (n > 0) { const a = Math.min(n, l.flor); l.flor -= a; l.compra -= n - a; falta -= n; pasa.push({ semana: semanaDe.get(d - 1), d: d - 1, tallos: round(n) }); }
    }
    for (let p = d - 1; p >= Math.max(1, d - MOVER_COMPRA_SEMANAS) && falta > 0; p--) {
      const l = libreDe(g, p), n = Math.min(falta, l.compra);
      if (n > 0) { l.compra -= n; falta -= n; mueve.push({ semana: semanaDe.get(p), d: p, tallos: round(n) }); }
    }
    return { pasa, mueve, falta };
  }

  // todos los faltantes capturados, en orden de semana: cada uno toma lo que sobró antes
  const orden = (a, b) => a.d - b.d || b.falta - a.falta;
  for (const f of [...faltan].sort(orden)) { f.antes = deAntes(f.g, f.d, f.falta); f.neto = f.falta - f.antes.pasa.reduce((t, p) => t + p.tallos, 0); }
  // cuáles se planean: los más grandes que no cubre el sobrante de la semana anterior
  const cumple = f => (!flores || flores.includes(f.g)) && (dPedida == null || f.d === dPedida);
  const max = Math.max(1, Math.min(5, Number(opts.cuantos) || 3));
  const candidatos = faltan.filter(cumple).sort((a, b) => b.neto - a.neto);
  const completos = candidatos.filter(f => f.d <= finCompra);
  const elegidos = (completos.length ? completos : candidatos).slice(0, max);
  const esElegido = new Set(elegidos.map(f => `${f.g}|${f.d}`));

  // lo que le sobra a una flor esa semana sin quitarle lo que ella misma necesita la siguiente
  const usado = new Map();
  function sobra(producto, g, d) {
    const x = hay(g, d);
    if (!x || x.dif <= 0) return 0;
    const sig = hay(g, d + 1);
    const reserva = sig && d + 1 <= fin ? Math.max(0, -sig.dif) : 0;
    const general = x.dif - reserva - (usado.get(`${g}|${d}`) || 0);
    const color = (x.colores.get(producto) || 0) - (usado.get(`${producto}|${g}|${d}`) || 0);
    return Math.max(0, Math.min(general, color));
  }

  function recetas(g, d, falta) {
    const grupos = new Map();
    for (const f of filas) {
      if (!f.pedido || f.d !== d || !f.ramos) continue;
      const k = `${f.cliente}|${f.descripcion}`;
      if (!grupos.has(k)) grupos.set(k, { cliente: f.cliente, descripcion: f.descripcion, filas: [], ordenes: new Map() });
      const G = grupos.get(k);
      G.filas.push(f);
      const o = `${f.orden}|${f.carga}|${f.fecha}`;
      if (!G.ordenes.has(o)) G.ordenes.set(o, { ramos: f.ramos, estimado: f.estimado, conFlor: false });
      if (f.general === g) G.ordenes.get(o).conFlor = true;
    }
    // las flores que cada cliente ya usa en sus bouquets
    const usa = new Map();
    for (const f of filas) if (f.pedido) { const k = norm(f.cliente); if (!usa.has(k)) usa.set(k, new Map()); usa.get(k).set(f.producto, f); }
    const lista = [];
    for (const G of grupos.values()) {
      if (new Set(G.filas.map(f => f.general)).size < 3) continue; // no es bouquet mixto
      const ord = [...G.ordenes.values()].filter(o => o.conFlor);
      const ramos = ord.reduce((t, o) => t + o.ramos, 0);
      const mios = G.filas.filter(f => f.general === g);
      const total = mios.reduce((t, f) => t + f.tallos, 0);
      if (!ramos || total / ramos < RECETA_MIN_POR_RAMO) continue;
      // se quita del color que más falta (nunca uno que sobra) entre los que llevan al menos 1 por ramo
      const colores = new Map();
      for (const f of mios) { if (!colores.has(f.producto)) colores.set(f.producto, { f, n: 0 }); colores.get(f.producto).n += f.tallos; }
      const cols = [...colores.entries()].filter(([p, c]) => c.n / ramos >= 1 && (hay(g, d).colores.get(p) || 0) < 0).sort((a, b) => (hay(g, d).colores.get(a[0]) || 0) - (hay(g, d).colores.get(b[0]) || 0));
      if (!cols.length) continue;
      lista.push({ G, ramos, total, quita: cols[0], porCaja: Math.max(1, G.filas[0].porCaja || 1), firmes: ord.filter(o => !o.estimado).reduce((t, o) => t + o.ramos, 0) });
    }
    lista.sort((a, b) => b.ramos - a.ramos);
    const pasos = [];
    for (const L of lista) {
      if (falta <= 0 || pasos.length >= MAX_RECETAS) break;
      const propias = new Set(L.G.filas.map(f => f.producto));
      const follaje = FOLLAJE.test(g);
      const opciones = [...(usa.get(norm(L.G.cliente)) || new Map()).values()]
        .filter(f => f.general !== g && FOLLAJE.test(f.general) === follaje)
        .map(f => ({ f, propia: propias.has(f.producto), hay: sobra(f.producto, f.general, d) }))
        .filter(o => o.hay >= L.porCaja)
        .sort((a, b) => (b.propia - a.propia) || (b.hay - a.hay));
      let quedan = Math.min(L.ramos, Math.ceil(falta / L.porCaja) * L.porCaja);
      const alcanza = opciones.slice(0, MAX_SUSTITUTOS).reduce((t, o) => t + o.hay, 0);
      if (Math.min(quedan, alcanza) < Math.min(RECETA_MIN_TALLOS, falta)) continue;
      const por = [];
      for (const o of opciones) {
        if (quedan < L.porCaja || por.length >= MAX_SUSTITUTOS) break;
        const n = Math.floor(Math.min(quedan, sobra(o.f.producto, o.f.general, d)) / L.porCaja) * L.porCaja;
        if (n < Math.max(L.porCaja, L.ramos * 0.1)) continue; // pedacitos no
        const aparta = x => { suma(usado, `${o.f.general}|${d}`, x); suma(usado, `${o.f.producto}|${o.f.general}|${d}`, x); };
        aparta(n);
        por.push({ producto: o.f.producto, f: o.f, aparta, ramos: n, ya_en_la_receta: o.propia });
        quedan -= n;
      }
      const n = por.reduce((t, p) => t + p.ramos, 0);
      if (n < Math.min(RECETA_MIN_TALLOS, falta)) { for (const p of por) p.aparta(-p.ramos); continue; }
      falta -= n;
      const [prod, c] = L.quita;
      const semana = semanaDe.get(d);
      pasos.push({
        cliente: L.G.cliente, bouquet: L.G.descripcion, ramos_totales: L.ramos, ramos_firmes: L.firmes, ramos_estimados: L.ramos - L.firmes,
        tallos_por_ramo_hoy: Math.round(100 * L.total / L.ramos) / 100,
        cambio: `en ${n} ramos: 1 ${prod} menos`, por, tallos_cubiertos: n,
        pasos_para_simular: !opts.para_simular ? undefined : [
          { tipo: 'modificar_pedidos', filtro: { cliente: L.G.cliente, descripcion: L.G.descripcion, flor: c.f.flor, ...(c.f.color ? { color: c.f.color } : {}), semana }, accion: 'multiplicar', factor: Math.round(10000 * (1 - n / c.n)) / 10000 },
          ...por.map(p => ({ tipo: 'pedido', cliente: L.G.cliente, flor: p.f.flor, ...(p.f.color ? { color: p.f.color } : {}), semana, tallos: p.ramos }))
        ],
        _prod: prod
      });
      for (const p of por) { delete p.f; delete p.aparta; }
    }
    return { pasos, falta: Math.max(0, falta) };
  }

  const planes = [];
  for (const f of [...elegidos].sort(orden)) {
    const antes = f.antes;
    const x = hay(f.g, f.d);
    const colores = new Map([...x.colores].map(([k, n]) => [k, n]));
    // color de lo que viene de otras semanas: el que sobró allá
    const reparte = p => {
      let n = p.tallos;
      const cols = [];
      for (const [prod, s] of enOrden(hay(f.g, p.d).colores)) { if (s <= 0 || n <= 0) break; const t = Math.min(n, s); cols.push({ color: prod, tallos: round(t) }); suma(colores, prod, t); n -= t; }
      return { de_semana: p.semana, tallos: p.tallos, colores: cols };
    };
    const pasa = antes.pasa.map(reparte), mueve = antes.mueve.map(reparte);
    const rec = recetas(f.g, f.d, antes.falta);
    for (const p of rec.pasos) { suma(colores, p._prod, p.tallos_cubiertos); delete p._prod; }
    const comprar = round(rec.falta);

    // pedidos de esa flor en esa semana, por cliente y producto
    const ped = new Map();
    for (const r of filas) {
      if (!r.pedido || r.d !== f.d) continue;
      const k = `${r.cliente}|${r.descripcion}|${r.estimado}`;
      if (!ped.has(k)) ped.set(k, { cliente: r.cliente, producto: r.descripcion, estimado: r.estimado, tallos: 0, otros: 0 });
      ped.get(k)[r.general === f.g ? 'tallos' : 'otros'] += r.tallos;
    }
    const conFlor = [...ped.values()].filter(p => p.tallos > 0).sort((a, b) => b.tallos - a.tallos);
    const puros = conFlor.filter(p => p.otros <= p.tallos * 0.05);
    const quita = p => ({ cliente: p.cliente, producto: p.producto, tallos: round(p.tallos) });
    const estPuros = puros.filter(p => p.estimado), totalEst = estPuros.reduce((t, p) => t + p.tallos, 0);
    const firPuros = puros.filter(p => !p.estimado);
    const faltaColor = [...colores].filter(([, n]) => n < -0.5).sort((a, b) => a[1] - b[1]).map(([k, n]) => ({ color: k, tallos: round(-n) }));
    const sobraColor = enOrden(colores).filter(([, n]) => n > 0.5).slice(0, 4).map(([k, n]) => ({ color: k, tallos: round(n) }));
    planes.push({
      flor: f.g, semana: f.semana, faltan: round(f.falta),
      cuentas: { inventario: round(x.inventario), corte: round(x.corte), compra: round(x.compra), pedidos_firmes: round(x.firme), pedidos_estimados: round(x.estimado) },
      aviso: f.d > finCompra ? 'Esa semana todavía no tiene ninguna compra capturada: el faltante puede ser solo captura pendiente' : undefined,
      paso_1_sobrante_semana_anterior: pasa.length ? pasa : undefined,
      paso_2_mover_compra_que_sobra: mueve.length ? mueve : undefined,
      paso_3_recetas: rec.pasos.length ? rec.pasos : undefined,
      paso_4_comprar: { tallos: comprar, colores_que_faltan: faltaColor.slice(0, 6), colores_que_sobran: sobraColor.length ? sobraColor : undefined },
      para_comprar_menos: estPuros.length ? { nota: 'Pedidos ESTIMADOS de solo esa flor (hay que negociarlos con el cliente)', total: round(totalEst), compra_si_se_quitaran_todos: Math.max(0, comprar - round(totalEst)), pedidos: estPuros.slice(0, 6).map(quita) } : undefined,
      firmes_de_solo_esa_flor: firPuros.length ? { total: round(firPuros.reduce((t, p) => t + p.tallos, 0)), pedidos: firPuros.slice(0, 4).map(quita) } : undefined
    });
  }

  // faltantes por color que el total esconde (la flor general alcanza, pero no sus colores)
  const porColor = [];
  for (const g of generales) for (let d = 0; d <= finCompra; d++) {
    const x = hay(g, d);
    if (!x || x.dif < 0 || !cumple({ g, d })) continue;
    const f = [...x.colores].filter(([, n]) => n < -1000).sort((a, b) => a[1] - b[1]);
    const t = f.reduce((s, [, n]) => s - n, 0);
    if (t >= 5000) porColor.push({ flor: g, semana: semanaDe.get(d), total_flor_sobra: round(x.dif), faltan_por_color: f.slice(0, 4).map(([k, n]) => ({ color: k, tallos: round(-n) })), sobran_por_color: enOrden(x.colores).filter(([, n]) => n > 1000).slice(0, 3).map(([k, n]) => ({ color: k, tallos: round(n) })), t });
  }
  porColor.sort((a, b) => b.t - a.t);

  return {
    base: `Hoja Append, desde hoy (semana ${actual}). Sin PRESUPUESTO ni INVENTARIO VIERNES. No incluye los filtros de la tabla abierta ni simulaciones.`,
    capturado_hasta: { corte: semanaDe.get(finCorte), compra: semanaDe.get(finCompra) },
    planes: planes.sort((a, b) => b.faltan - a.faltan),
    nota: planes.length ? undefined : 'No hay faltante con eso: la oferta capturada alcanza, o esa semana todavía no se captura (ver pedidos_sin_captura)',
    otros_faltantes: candidatos.filter(f => !esElegido.has(`${f.g}|${f.d}`)).slice(0, 15).map(f => ({ flor: f.g, semana: f.semana, faltan: round(f.falta), los_cubre_la_semana_anterior: f.neto < 1 || undefined, sin_compra_capturada: f.d > finCompra || undefined })),
    alcanza_el_total_pero_no_el_color: porColor.slice(0, 4).map(({ t, ...r }) => r),
    pedidos_sin_captura: Object.fromEntries([...sinCapturar].map(([w, n]) => [`semana ${w}`, round(n)])),
    por_confirmar: 'Que el proveedor pueda mover o surtir la compra, que el cliente acepte el cambio de receta o color, y cuántos días aguanta la flor que pasa de una semana a otra.'
  };
}

module.exports = { planear, distancia };
