// Planeación: pantalla. Los datos vienen de /api/planeacion (planeacion.js); aquí se suman según lo que se escoja.
(function () {
  const $ = id => document.getElementById(id);
  const esc = v => String(v ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const N = x => Math.round(x).toLocaleString('en-US');
  const MES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  const dia = (s, n = 0) => new Date(Date.parse(`${s}T00:00:00Z`) + n * 864e5);
  const rango = s => { const a = dia(s), b = dia(s, 6); return `${a.getUTCDate()}${a.getUTCMonth() === b.getUTCMonth() ? '' : ` ${MES[a.getUTCMonth()]}`}–${b.getUTCDate()} ${MES[b.getUTCMonth()]}`; };
  const fecha = s => `${dia(s).getUTCDate()} ${MES[dia(s).getUTCMonth()]} ${dia(s).getUTCFullYear()}`;
  const form = $('controles'), lista = $('lista'), panel = $('panel');

  let d = null, aj = {};              // datos del servidor y ajustes guardados
  let sel = { clientes: null };
  let pedido = 0;

  const estado = (t, ms = 2500) => { $('estado').textContent = t; clearTimeout(estado.t); if (ms) estado.t = setTimeout(() => { $('estado').textContent = ''; }, ms); };

  // ------------------------------------------------------------ datos
  async function cargar(aviso) {
    const mio = ++pedido;
    if (aviso) estado(aviso, 0);
    const q = new URLSearchParams({ base: form.base.value, tipos: [...form.querySelectorAll('[name=tipo]:checked')].map(x => x.value).join(',') });
    if (form.ver.value === 'otra' && form.otra.value) q.set('otra', [0, 1, 2].map(i => dia(form.otra.value, i * 7).toISOString().slice(0, 10)).join(','));
    try {
      const r = await fetch(`/api/planeacion?${q}`);
      if (!r.ok) throw new Error();
      const x = await r.json();
      if (mio !== pedido) return;
      d = x; aj = x.ajustes;
      opciones(); estado(''); pintar();
    } catch (e) {
      if (mio !== pedido) return;
      estado('');
      if (!d) lista.innerHTML = '<div class="vacio"><p>No se pudieron leer los datos.</p><p><button class="boton" data-otra>Intentar otra vez</button></p></div>';
      else estado('No se pudieron actualizar los datos. Se ven los anteriores.', 6000);
    }
  }

  // guarda en el servidor; si falla, regresa lo que había
  async function guardar(cambios) {
    const antes = {};
    for (const k in cambios) { antes[k] = aj[k]; if (cambios[k] === null) delete aj[k]; else aj[k] = cambios[k]; }
    pintar();
    try {
      const r = await fetch('/api/planeacion', { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ cambios }) });
      if (!r.ok) throw new Error();
      estado('Guardado', 1200);
    } catch (e) {
      for (const k in antes) if (antes[k] === undefined) delete aj[k]; else aj[k] = antes[k];
      pintar(); estado('No se guardó. Revisa la conexión e intenta otra vez.', 6000);
    }
  }

  function opciones() {
    const s = form.ver, v = s.value || '5';
    const nums = sats => { const n = sats.map(x => d.semanas.find(w => w.sat === x)?.n).filter(Boolean); return n.length ? ` (sem ${n[0]} a ${n[n.length - 1]})` : ''; };
    s.innerHTML = `<option value="5">Próximas 5 semanas${nums(d.semanas.slice(1, 6).map(w => w.sat))}</option>`
      + d.eventos.map((e, i) => `<option value="e${i}">${esc(e.nombre)}${nums(e.sats)}</option>`).join('') + '<option value="otra">Otra fecha (3 semanas)</option>';
    s.value = v;
    $('datos').textContent = `Pedidos: ${d.pedidosDe ? new Date(d.pedidosDe).toLocaleString('es-MX', { day: 'numeric', month: 'short', hour: 'numeric', minute: '2-digit' }) : 'sin fecha'} · Historial hasta ${fecha(d.historialHasta)}`;
  }
  // semanas (índices) de la lista de clientes
  function semanasVer() {
    const v = form.ver.value;
    if (v === '5') return [1, 2, 3, 4, 5];
    const sats = v === 'otra' ? (form.otra.value ? [0, 1, 2].map(i => { const x = dia(form.otra.value, i * 7); x.setUTCDate(x.getUTCDate() - (x.getUTCDay() + 1) % 7); return x.toISOString().slice(0, 10); }) : []) : d.eventos[+v.slice(1)].sats;
    return sats.map(x => d.semanas.findIndex(w => w.sat === x)).filter(i => i > 0);
  }

  // ------------------------------------------------------------ cuentas
  const automatico = c => d.clientes[c].activo && !d.clientes[c].duda;
  const incluido = (c, w) => aj[`inc|${d.clientes[c].nombre}|${d.semanas[w].sat}`] ?? automatico(c);
  const volumen = w => aj[`vol|${d.semanas[w].sat}`] ?? 100;
  const claveCaja = s => `caj|${d.clientes[s[0]].nombre}|${d.semanas[s[2]].sat}|${s[1]}`;
  const cajasDe = s => aj[claveCaja(s)] ?? Math.round(s[3] * volumen(s[2]) / 100);
  const porCaja = s => d.recetas[s[4]].reduce((a, r) => a + r[2], 0);

  // ------------------------------------------------------------ pintar
  function pintar() {
    if (!d) return;
    $('lbOtra').hidden = form.ver.value !== 'otra';
    $('avisoTipo').hidden = !form.querySelector('[name=tipo][value=Estimado]').checked;
    const cs = clientesSin(semanasVer());
    $('nClientes').textContent = `(${cs.length})`;
    const guarda = [lista.scrollTop, lista.scrollLeft, panel.scrollTop];
    const foco = document.activeElement?.dataset?.foco;
    verClientes(cs);
    [lista.scrollTop, lista.scrollLeft, panel.scrollTop] = guarda;
    if (foco) document.querySelector(`[data-foco="${CSS.escape(foco)}"]`)?.focus({ preventScroll: true });
  }
  const cabezas = (ws, extra) => ws.map(w => `<th scope="col">Sem ${d.semanas[w].n}<small>${rango(d.semanas[w].sat)}</small>${extra ? extra(w) : ''}</th>`).join('');

  // ---- Clientes sin pedido
  function clientesSin(ws) {
    const m = new Map();
    for (const s of d.sug) {
      if (!ws.includes(s[2])) continue;
      let o = m.get(s[0]); if (!o) m.set(s[0], o = { c: s[0], w: {}, si: 0, conf: 0, tope: {} });
      const q = cajasDe(s) * porCaja(s);
      o.w[s[2]] = (o.w[s[2]] || 0) + q;
      if (s[5]) o.tope[s[2]] = true;
      if (incluido(s[0], s[2])) o.si += q;
      else if (!automatico(s[0]) && aj[`inc|${d.clientes[s[0]].nombre}|${d.semanas[s[2]].sat}`] === undefined) o.conf += q;
    }
    return [...m.values()];
  }
  function verClientes(cs) {
    const ws = semanasVer();
    if (!ws.length) { lista.innerHTML = '<p class="vacio">Escoge una fecha futura para ver qué clientes faltan.</p>'; panel.innerHTML = ''; return; }
    if (document.activeElement !== form.vol) { const vs = new Set(ws.map(volumen)); form.vol.value = vs.size === 1 ? [...vs][0] : ''; form.vol.placeholder = vs.size === 1 ? '' : 'varía'; }
    const tiene = new Map(), compro = new Map();
    for (const [, , w, t, c, q] of d.filas) if (c >= 0 && ws.includes(w)) tiene.set(`${c}|${w}`, (tiene.get(`${c}|${w}`) || 0) + q);
    for (const [c, , w, q] of d.compro) if (ws.includes(w)) compro.set(c, (compro.get(c) || 0) + q);
    const tot = o => ws.reduce((a, w) => a + (o.w[w] || 0), 0);
    cs.sort((a, b) => tot(b) - tot(a) || d.clientes[a.c].nombre.localeCompare(d.clientes[b.c].nombre));
    if (!cs.some(o => o.c === sel.clientes)) sel.clientes = cs.length ? cs[0].c : null;
    const si = cs.filter(o => o.si), conf = cs.filter(o => o.conf);
    const suma = (l, k) => l.reduce((a, o) => a + o[k], 0);
    const bases = new Set(ws.map(w => d.semanas[w].base));
    lista.innerHTML = `<p class="resumen"><b>${N(suma(si, 'si'))}</b> tallos sugeridos en Sí (${si.length} clientes)${conf.length ? ` &nbsp; <span class="conf"><b>${N(suma(conf, 'conf'))}</b> por confirmar, no se suman (${conf.length} clientes)</span>` : ''}</p>
      ${cs.length ? `<table class="grande clientes"><thead><tr><th scope="col">Cliente</th><th scope="col">Compraba<small>${bases.size > 1 ? 'según la semana' : bases.has('anio') ? 'el año pasado' : 'últimas 4 semanas'}</small></th>
        ${cabezas(ws, w => `<small>${d.semanas[w].base === 'anio' ? 'año pasado' : 'promedio'}</small>`)}<th scope="col">Sugerido</th><th scope="col" class="txt">¿Incluir?</th><th scope="col" class="txt">Situación</th></tr></thead><tbody>
      ${cs.map(o => {
        const c = d.clientes[o.c], mios = ws.filter(w => o.w[w] !== undefined), sis = mios.filter(w => incluido(o.c, w));
        const nadie = !automatico(o.c) && mios.every(w => aj[`inc|${c.nombre}|${d.semanas[w].sat}`] === undefined);
        const sit = c.duda ? `<span class="duda">${esc(c.duda)}</span>` : c.activo ? 'Compra actualmente' : `<span class="duda">${c.ult ? `Sin pedidos desde ${fecha(c.ult)}` : 'Sin pedidos recientes'}</span>`;
        return `<tr${o.c === sel.clientes ? ' class="sel"' : ''}><th scope="row"><button class="enlace" data-cliente="${o.c}" data-foco="c${o.c}">${esc(c.nombre)}</button></th><td>${N(compro.get(o.c) || 0)}</td>
          ${ws.map(w => o.w[w] !== undefined ? `<td class="sug">${o.tope[w] ? '<span title="Bajó porque el cliente ya pidió más en otra semana">* </span>' : ''}${N(o.w[w])}</td>` : tiene.get(`${o.c}|${w}`) ? `<td class="ya"><small>ya tiene</small>${N(tiene.get(`${o.c}|${w}`))}</td>` : '<td class="nada">–</td>').join('')}
          <td><b>${N(tot(o))}</b></td><td class="txt"><span class="sino" role="group" aria-label="¿Incluir a ${esc(c.nombre)}?"><button class="si" data-inc="1" data-c="${o.c}" data-foco="s${o.c}" aria-pressed="${sis.length === mios.length}">Sí</button><button class="no" data-inc="0" data-c="${o.c}" data-foco="n${o.c}" aria-pressed="${!sis.length && !nadie}">No</button></span></td><td class="txt">${sit}</td></tr>`;
      }).join('')}</tbody></table>
      <div class="leyenda"><span><i class="sug" style="border:1px solid #c3b67a"></i>Sugerido, se puede cambiar</span><span>* Bajó porque el cliente ya pidió más en otra semana</span><span>Solo salen semanas sin pedido firme ni estimado</span></div>` : '<p class="vacio">Todos los clientes ya tienen pedido o estimado en estas semanas.</p>'}`;
    panelCliente(ws);
  }

  function panelCliente(ws) {
    if (sel.clientes === null) { panel.innerHTML = ''; return; }
    const c = d.clientes[sel.clientes], items = d.sug.filter(s => s[0] === sel.clientes && ws.includes(s[2]));
    const vs = ws.filter(w => items.some(s => s[2] === w)), prods = new Map();
    for (const s of items) { const o = prods.get(s[1]) || prods.set(s[1], {}).get(s[1]); o[s[2]] = s; }
    const t = o => vs.reduce((a, w) => a + (o[w] ? cajasDe(o[w]) * porCaja(o[w]) : 0), 0);
    const flores = new Map();
    for (const s of items) for (const [f, k, q] of d.recetas[s[4]]) { const n = `${f} ${k === 'SIN COLOR' ? '' : k}`; flores.set(n, (flores.get(n) || 0) + q * cajasDe(s)); }
    const cambiados = items.filter(s => aj[claveCaja(s)] !== undefined);
    panel.innerHTML = `<h1>${esc(c.nombre)}</h1><p class="sub">${c.ult ? `Último pedido: ${fecha(c.ult)}` : 'Sin pedidos en el historial'}</p>
      <h2>Cajas sugeridas</h2><p class="sub">Cambia las cajas si hace falta.</p>
      <table class="cajas"><thead><tr><th scope="col">Producto</th>${vs.map(w => `<th scope="col">Sem ${d.semanas[w].n}</th>`).join('')}<th scope="col">Tallos</th></tr></thead><tbody>
      ${[...prods].sort((a, b) => t(b[1]) - t(a[1])).map(([p, o], i) => `<tr><td>${esc(p)}</td>${vs.map(w => o[w] ? `<td><input type="number" min="0" max="99999" step="1" class="edita${aj[claveCaja(o[w])] !== undefined ? ' cambio' : ''}" data-caja="${d.sug.indexOf(o[w])}" data-foco="k${d.sug.indexOf(o[w])}" value="${cajasDe(o[w])}" aria-label="Cajas de ${esc(p)}, semana ${d.semanas[w].n}"></td>` : '<td>–</td>').join('')}<td>${N(t(o))}</td></tr>`).join('')}</tbody></table>
      ${cambiados.length ? `<p class="linea"><button class="boton" data-regresar>Regresar a lo sugerido</button></p>` : ''}
      <h2>¿Qué flor usaría?</h2><table><tbody>${[...flores].sort((a, b) => b[1] - a[1]).slice(0, 15).map(([f, q]) => `<tr><td>${esc(f)}</td><td>${N(q)}</td></tr>`).join('')}</tbody></table>
      ${flores.size > 15 ? `<p class="sub">Y otras ${flores.size - 15}.</p>` : ''}`;
  }

  // ------------------------------------------------------------ eventos
  document.addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return;
    const p = b.dataset;
    if (p.cliente) { sel.clientes = +p.cliente; panel.scrollTop = 0; pintar(); }
    else if (p.inc) {
      const c = +p.c, cambios = {};
      for (const w of semanasVer()) if (d.sug.some(s => s[0] === c && s[2] === w)) cambios[`inc|${d.clientes[c].nombre}|${d.semanas[w].sat}`] = p.inc === '1';
      sel.clientes = c; guardar(cambios);
    }
    else if (p.regresar !== undefined) { const ws = semanasVer(), cambios = {}; for (const s of d.sug) if (s[0] === sel.clientes && ws.includes(s[2]) && aj[claveCaja(s)] !== undefined) cambios[claveCaja(s)] = null; guardar(cambios); }
    else if (p.otra !== undefined) cargar('Leyendo…');
  });
  const numero = (i, max) => { const v = Number(i.value); return i.value.trim() === '' || !Number.isFinite(v) || v < 0 || v > max ? null : v; };
  document.addEventListener('change', e => {
    const i = e.target;
    if (!d) return;
    if (i.dataset.caja !== undefined) {
      const s = d.sug[+i.dataset.caja], v = numero(i, 99999);
      if (v === null) return pintar();
      const n = Math.round(v), auto = Math.round(s[3] * volumen(s[2]) / 100);
      guardar({ [claveCaja(s)]: n === auto ? null : n });
    } else if (i.name === 'vol') {
      const ws = semanasVer(), v = numero(i, 300); if (v === null || !ws.length) { i.value = ws.length ? volumen(ws[0]) : 100; return; }
      guardar(Object.fromEntries(ws.map(w => [`vol|${d.semanas[w].sat}`, v === 100 ? null : v])));
    } else if (i.name === 'ver') { if (i.value === 'otra' && form.otra.value) cargar('Leyendo…'); else pintar(); if (i.value === 'otra') form.otra.focus(); }
    else if (['otra', 'base', 'tipo'].includes(i.name)) cargar('Leyendo…');
  });
  form.addEventListener('submit', e => e.preventDefault());
  lista.innerHTML = '<p class="vacio">Leyendo pedidos e historial…</p>';
  cargar();
})();
