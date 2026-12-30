// Planeación: pantalla. Los datos vienen de /api/planeacion (planeacion.js); aquí se suman según lo que se escoja.
(function () {
  const $ = id => document.getElementById(id);
  const esc = v => String(v ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const N = x => Math.round(x).toLocaleString('en-US');
  const MES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  const dia = (s, n = 0) => new Date(Date.parse(`${s}T00:00:00Z`) + n * 864e5);
  const dias = s => { const a = dia(s), b = dia(s, 6); return `${a.getUTCDate()}${a.getUTCMonth() === b.getUTCMonth() ? '' : ` ${MES[a.getUTCMonth()]}`}–${b.getUTCDate()} ${MES[b.getUTCMonth()]}`; };
  const fecha = s => `${dia(s).getUTCDate()} ${MES[dia(s).getUTCMonth()]} ${dia(s).getUTCFullYear()}`;
  const form = $('controles'), lista = $('lista'), panel = $('panel');

  let d = null, aj = {};              // datos del servidor y ajustes guardados
  let sel = { clientes: null };
  let rango = null, rangoOk = null;   // semanas escogidas en Desde y Hasta: [sábado, sábado] (null = las de la opción)
  let verTotal = false;               // Total por flor: abierto o cerrado
  const abiertos = new Set();         // productos con su flor a la vista
  let filtro = null;                  // nombres escogidos en Cliente (null = todos); no se guarda
  let pedido = 0;

  const estado = (t, ms = 2500) => { $('estado').textContent = t; clearTimeout(estado.t); if (ms) estado.t = setTimeout(() => { $('estado').textContent = ''; }, ms); };

  // ------------------------------------------------------------ semanas
  const mas = (sat, n) => dia(sat, n * 7).toISOString().slice(0, 10);
  // número de semana, igual que en Reunion: la semana ISO del lunes que sigue a ese sábado
  const numSem = sat => { const j = dia(sat, 5), a = Date.UTC(j.getUTCFullYear(), 0, 1); return Math.floor((j - a) / 864e5 / 7) + 1; };
  function satsBase() {
    const v = form.ver.value || '5';
    if (v === 'otra') { if (!form.otra.value) return []; const x = dia(form.otra.value); x.setUTCDate(x.getUTCDate() - (x.getUTCDay() + 1) % 7); const s = x.toISOString().slice(0, 10); return [0, 1, 2].map(i => mas(s, i)); }
    if (!d) return [];
    return v === '5' ? d.semanas.slice(1, 6).map(w => w.sat) : d.eventos[+v.slice(1)].sats;
  }
  function satsVer() {
    if (!rango) return satsBase();
    const l = []; for (let s = rango[0]; s <= rango[1]; s = mas(s, 1)) l.push(s);
    return l;
  }
  function consulta() {
    const q = new URLSearchParams({ base: form.base.value, tipos: [...form.querySelectorAll('[name=tipo]:checked')].map(x => x.value).join(',') });
    if (rango || form.ver.value === 'otra') q.set('otra', satsVer().join(','));
    if (rango && form.ver.value.startsWith('e')) q.set('anio', satsVer().join(','));
    return String(q);
  }
  // Desde y Hasta: solo semanas futuras y como máximo d.maxVer juntas
  function pintarRango() {
    const sats = satsVer(), hay = !!d.maxVer && sats.length > 0;
    for (const l of form.querySelectorAll('.lbRango')) l.hidden = !hay;
    if (!hay) return;
    const a = sats[0], b = sats[sats.length - 1], prox = d.semanas[1].sat, op = (s, v) => `<option value="${s}"${s === v ? ' selected' : ''}>Sem ${numSem(s)}</option>`;
    const desde = [], hasta = [];
    for (let i = d.maxVer - 1; i >= 0; i--) { const s = mas(b, -i); if (s >= prox || s === a) desde.push(op(s, a)); }
    for (let i = 0; i < d.maxVer; i++) hasta.push(op(mas(a, i), b));
    form.desde.innerHTML = desde.join(''); form.hasta.innerHTML = hasta.join('');
  }

  // ------------------------------------------------------------ datos
  async function cargar(aviso) {
    const mio = ++pedido;
    if (aviso) estado(aviso, 0);
    const q = consulta();
    try {
      const r = await fetch(`/api/planeacion?${q}`);
      if (!r.ok) throw new Error();
      const x = await r.json();
      if (mio !== pedido) return;
      d = x; d.q = q; aj = x.ajustes; rangoOk = rango;
      opciones(); estado(''); pintar();
    } catch (e) {
      if (mio !== pedido) return;
      estado(''); rango = rangoOk;
      if (d) pintar();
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
    const nums = sats => { const n = sats.map(x => d.semanas.find(w => w.sat === x)?.n).filter(Boolean); return n.length && !d.maxVer ? ` (sem ${n[0]} a ${n[n.length - 1]})` : ''; };
    s.innerHTML = `<option value="5">Próximas ${d.maxVer ? '' : '5 '}semanas${nums(d.semanas.slice(1, 6).map(w => w.sat))}</option>`
      + d.eventos.map((e, i) => `<option value="e${i}">${esc(e.nombre)}${nums(e.sats)}</option>`).join('') + '<option value="otra">Otra fecha</option>';
    s.value = v;
  }
  // semanas (índices) de la lista de clientes
  function semanasVer() {
    return satsVer().map(x => d.semanas.findIndex(w => w.sat === x)).filter(i => i > 0);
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
    pintarRango();
    $('avisoTipo').hidden = !form.querySelector('[name=tipo][value=Estimado]').checked;
    const todos = clientesSin(semanasVer()), cs = filtro ? todos.filter(o => filtro.has(d.clientes[o.c].nombre)) : todos;
    $('titulo').textContent = form.mostrar.value === 'todos' ? 'Clientes' : 'Clientes sin pedido';
    $('nClientes').textContent = filtro ? `(${cs.length} de ${todos.length})` : `(${cs.length})`;
    const guarda = [lista.scrollTop, lista.scrollLeft, panel.scrollTop];
    const foco = document.activeElement?.dataset?.foco;
    verClientes(cs, todos.length);
    [lista.scrollTop, lista.scrollLeft, panel.scrollTop] = guarda;
    if (foco) document.querySelector(`[data-foco="${CSS.escape(foco)}"]`)?.focus({ preventScroll: true });
  }
  const cabezas = (ws, extra) => ws.map(w => `<th scope="col">Sem ${d.semanas[w].n}<small>${dias(d.semanas[w].sat)}</small>${extra ? extra(w) : ''}</th>`).join('');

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
    // Todos: también los que ya pidieron o compraban en estas semanas, aunque no haya nada que sugerir
    if (form.mostrar.value === 'todos') {
      const mas = c => { if (c >= 0 && !m.has(c)) m.set(c, { c, w: {}, si: 0, conf: 0, tope: {} }); };
      for (const [, , w, , c, q] of d.filas) if (q > 0 && ws.includes(w)) mas(c);
      for (const [c, , w, q] of d.compro) if (q > 0 && ws.includes(w)) mas(c);
    }
    return [...m.values()];
  }
  function verClientes(cs, total) {
    const ws = semanasVer();
    if (!ws.length) { $('volSem').textContent = ''; lista.innerHTML = '<p class="vacio">Escoge una fecha futura para ver qué clientes faltan.</p>'; panel.innerHTML = ''; return; }
    if (document.activeElement !== form.vol) { const vs = new Set(ws.map(volumen)); form.vol.value = vs.size === 1 ? [...vs][0] : ''; form.vol.placeholder = vs.size === 1 ? '' : 'varía'; }
    const grupos = []; for (const w of ws) { const g = grupos[grupos.length - 1], n = d.semanas[w].n; if (g && g.v === volumen(w)) g.b = n; else grupos.push({ a: n, b: n, v: volumen(w) }); }
    $('volSem').textContent = grupos.length > 1 ? grupos.map(g => `Sem ${g.a}${g.b === g.a ? '' : ` a ${g.b}`}: ${g.v}%`).join(', ') : '';
    const tiene = new Map(), compro = new Map(), firme = new Set();
    for (const [, , w, t, c, q] of d.filas) if (c >= 0 && ws.includes(w)) { tiene.set(`${c}|${w}`, (tiene.get(`${c}|${w}`) || 0) + q); if (t === 'F' && q > 0) firme.add(c); }
    for (const [c, , w, q] of d.compro) if (ws.includes(w)) compro.set(c, (compro.get(c) || 0) + q);
    const tot = o => ws.reduce((a, w) => a + (o.w[w] || 0), 0);
    const ya = o => ws.reduce((a, w) => a + (tiene.get(`${o.c}|${w}`) || 0), 0);
    cs.sort((a, b) => tot(b) - tot(a) || (compro.get(b.c) || 0) - (compro.get(a.c) || 0) || ya(b) - ya(a) || d.clientes[a.c].nombre.localeCompare(d.clientes[b.c].nombre));
    if (!cs.some(o => o.c === sel.clientes)) sel.clientes = cs.length ? cs[0].c : null;
    const si = cs.filter(o => o.si), conf = cs.filter(o => o.conf);
    const suma = (l, k) => l.reduce((a, o) => a + o[k], 0);
    const bases = new Set(ws.map(w => d.semanas[w].base));
    lista.innerHTML = `<p class="resumen"><b>${N(suma(si, 'si'))}</b> tallos sugeridos en Sí (${si.length} clientes)${conf.length ? ` &nbsp; <span class="conf"><b>${N(suma(conf, 'conf'))}</b> por confirmar, no se suman (${conf.length} clientes)</span>` : ''}${filtro ? ` &nbsp; <span class="filtrado">Solo los clientes filtrados. <button class="enlace" data-quitar>Quitar filtro</button></span>` : ''}</p>
      ${cs.length ? `<table class="grande clientes"><thead><tr><th scope="col"><span class="conFiltro">Cliente <button class="embudo" data-filtro data-foco="filtro" aria-haspopup="dialog" aria-pressed="${!!filtro}" aria-label="Filtrar clientes" title="Filtrar clientes"><svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true"><path d="${filtro ? 'M1 1.5h10L7 6.5V11L5 9.5v-3z' : 'M2 4l4 4.5L10 4z'}" fill="currentColor"/></svg></button></span></th><th scope="col">Compraba<small>${bases.size > 1 ? 'según la semana' : bases.has('anio') ? 'el año pasado' : 'últimas 4 semanas'}</small></th><th scope="col">Ya tiene<small>este año</small></th>
        ${cabezas(ws, w => `<small>${d.semanas[w].base === 'anio' ? 'año pasado' : 'promedio'}</small>${ws.some(x => volumen(x) !== 100) ? `<small class="alVol${volumen(w) === 100 ? '' : ' otro'}">al ${volumen(w)}%</small>` : ''}`)}<th scope="col">Sugerido</th><th scope="col" class="txt">¿Incluir?</th><th scope="col" class="txt">Situación</th></tr></thead><tbody>
      ${cs.map(o => {
        const c = d.clientes[o.c], mios = ws.filter(w => o.w[w] !== undefined), sis = mios.filter(w => incluido(o.c, w));
        const nadie = !automatico(o.c) && mios.every(w => aj[`inc|${c.nombre}|${d.semanas[w].sat}`] === undefined);
        const sit = !mios.length && ya(o) ? (firme.has(o.c) ? 'Ya tiene pedido' : 'Solo estimado') : c.duda ? `<span class="duda">${esc(c.duda)}</span>` : c.activo ? 'Compra actualmente' : `<span class="duda">${c.ult ? `Sin pedidos desde ${fecha(c.ult)}` : 'Sin pedidos recientes'}</span>`;
        return `<tr${o.c === sel.clientes ? ' class="sel"' : ''}><th scope="row"><button class="enlace" data-cliente="${o.c}" data-foco="c${o.c}">${esc(c.nombre)}</button></th><td>${N(compro.get(o.c) || 0)}</td><td>${ya(o) ? N(ya(o)) : '–'}</td>
          ${ws.map(w => o.w[w] !== undefined ? `<td class="sug">${o.tope[w] ? '<span title="Bajó porque el cliente ya pidió más en otra semana">* </span>' : ''}${N(o.w[w])}</td>` : tiene.get(`${o.c}|${w}`) ? `<td class="ya"><small>ya tiene</small>${N(tiene.get(`${o.c}|${w}`))}</td>` : '<td class="nada">–</td>').join('')}
          <td>${mios.length ? `<b>${N(tot(o))}</b>` : '–'}</td><td class="txt">${!mios.length ? '' : `<span class="sino" role="group" aria-label="¿Incluir a ${esc(c.nombre)}?"><button class="si" data-inc="1" data-c="${o.c}" data-foco="s${o.c}" aria-pressed="${sis.length === mios.length}">Sí</button><button class="no" data-inc="0" data-c="${o.c}" data-foco="n${o.c}" aria-pressed="${!sis.length && !nadie}">No</button></span>`}</td><td class="txt">${sit}</td></tr>`;
      }).join('')}</tbody></table>
      <div class="leyenda"><span><i class="sug" style="border:1px solid #c3b67a"></i>Sugerido, se puede cambiar</span><span>* Bajó porque el cliente ya pidió más en otra semana</span><span>Solo salen semanas sin pedido firme ni estimado</span></div>` : `<p class="vacio">${total ? 'Los clientes filtrados no tienen sugerencias en estas semanas.' : 'Todos los clientes ya tienen pedido o estimado en estas semanas.'}</p>`}`;
    panelCliente(ws);
  }

  function panelCliente(ws) {
    if (sel.clientes === null) { panel.innerHTML = ''; return; }
    const c = d.clientes[sel.clientes], items = d.sug.filter(s => s[0] === sel.clientes && ws.includes(s[2]));
    if (!items.length) { panel.innerHTML = `<h1>${esc(c.nombre)}</h1><p class="sub">${c.ult ? `Último pedido: ${fecha(c.ult)}` : 'Sin pedidos en el historial'}</p><p class="nota">No hay nada que sugerir en estas semanas.</p>`; return; }
    const vs = ws.filter(w => items.some(s => s[2] === w)), prods = new Map();
    for (const s of items) { const o = prods.get(s[1]) || prods.set(s[1], {}).get(s[1]); o[s[2]] = s; }
    const t = o => vs.reduce((a, w) => a + (o[w] ? cajasDe(o[w]) * porCaja(o[w]) : 0), 0);
    const floresDe = ss => {
      const m = new Map();
      for (const s of ss) for (const [f, k, q] of d.recetas[s[4]]) { const n = `${f} ${k === 'SIN COLOR' ? '' : k}`; m.set(n, (m.get(n) || 0) + q * cajasDe(s)); }
      return [...m].filter(x => x[1] > 0).sort((a, b) => b[1] - a[1]);
    };
    const flecha = '<svg class="flecha" viewBox="0 0 12 12" width="12" height="12" aria-hidden="true"><path d="M4 2l4 4-4 4" fill="none" stroke="currentColor" stroke-width="1.8"/></svg>';
    const nombresP = [...prods.keys()];
    const cambiados = items.filter(s => aj[claveCaja(s)] !== undefined);
    panel.innerHTML = `<h1>${esc(c.nombre)}</h1><p class="sub">${c.ult ? `Último pedido: ${fecha(c.ult)}` : 'Sin pedidos en el historial'}</p>
      <h2>Cajas sugeridas</h2><p class="sub">Presiona un producto para ver su flor.</p>
      <table class="cajas"><thead><tr><th scope="col">Producto</th>${vs.map(w => `<th scope="col">Sem ${d.semanas[w].n}</th>`).join('')}<th scope="col">Tallos</th></tr></thead><tbody>
      ${[...prods].sort((a, b) => t(b[1]) - t(a[1])).map(([p, o]) => `<tr><td><button class="abre" data-abre="${nombresP.indexOf(p)}" data-foco="a${nombresP.indexOf(p)}" aria-expanded="${abiertos.has(p)}">${flecha}<span>${esc(p)}</span></button></td>${vs.map(w => o[w] ? `<td><input type="number" min="0" max="99999" step="1" class="edita${aj[claveCaja(o[w])] !== undefined ? ' cambio' : ''}" data-caja="${d.sug.indexOf(o[w])}" data-foco="k${d.sug.indexOf(o[w])}" value="${cajasDe(o[w])}" aria-label="Cajas de ${esc(p)}, semana ${d.semanas[w].n}"></td>` : '<td>–</td>').join('')}<td>${N(t(o))}</td></tr>${abiertos.has(p) ? floresDe(Object.values(o)).map(([f, q]) => `<tr class="flor"><td colspan="${vs.length + 1}">${esc(f)}</td><td>${N(q)}</td></tr>`).join('') || `<tr class="flor"><td colspan="${vs.length + 2}">Con 0 cajas no usa flor.</td></tr>` : ''}`).join('')}</tbody></table>
      ${cambiados.length ? `<p class="linea"><button class="boton" data-regresar>Regresar a lo sugerido</button></p>` : ''}
      <h2 class="totalFlor"><button class="abre" data-flores data-foco="flores" aria-expanded="${verTotal}">${flecha}<span>Total por flor</span></button></h2>
      ${verTotal ? `<table><tbody>${floresDe(items).map(([f, q]) => `<tr><td>${esc(f)}</td><td>${N(q)}</td></tr>`).join('')}</tbody></table>` : ''}`;
  }

  // ---- filtro de Cliente, como el de Excel y el de las hojas de Reunion
  const plano = t => t.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  let menu = null;
  function cerrarMenu(foco) { if (!menu) return; menu.remove(); menu = null; if (foco) document.querySelector('[data-filtro]')?.focus({ preventScroll: true }); }
  function abrirMenu(btn) {
    const nombres = clientesSin(semanasVer()).map(o => d.clientes[o.c].nombre).sort((a, b) => a.localeCompare(b, 'es', { sensitivity: 'base', numeric: true }));
    menu = document.createElement('form');
    menu.className = 'menuFiltro'; menu.setAttribute('role', 'dialog'); menu.setAttribute('aria-label', 'Filtrar clientes');
    menu.innerHTML = `<input type="search" placeholder="Buscar cliente" aria-label="Buscar cliente" autocomplete="off">
      <div class="opciones"><label><input type="checkbox" data-todo><span>(Seleccionar todo)</span></label>
      ${nombres.map((n, i) => `<label data-i="${i}"><input type="checkbox" value="${i}"${!filtro || filtro.has(n) ? ' checked' : ''}><span>${esc(n)}</span></label>`).join('')}<p hidden>No hay clientes con ese nombre.</p></div>
      <div class="pie"><button type="button" class="boton" data-cancelar>Cancelar</button><button class="boton principal">Aceptar</button></div>`;
    document.body.appendChild(menu);
    const r = btn.getBoundingClientRect();
    menu.style.left = `${Math.max(8, Math.min(innerWidth - menu.offsetWidth - 8, r.left))}px`;
    menu.style.top = `${Math.max(8, Math.min(innerHeight - menu.offsetHeight - 8, r.bottom + 4))}px`;
    const buscar = menu.querySelector('[type=search]'), todo = menu.querySelector('[data-todo]');
    const filas = [...menu.querySelectorAll('[data-i]')], caja = f => f.firstElementChild;
    const revisar = () => {
      const ven = filas.filter(f => !f.hidden), n = ven.filter(f => caja(f).checked).length;
      todo.checked = n > 0 && n === ven.length; todo.indeterminate = n > 0 && n < ven.length;
      todo.parentElement.hidden = !ven.length; menu.querySelector('p').hidden = ven.length > 0;
      menu.querySelector('.principal').disabled = !filas.some(f => caja(f).checked);
    };
    // al buscar quedan marcados solo los que coinciden, como en Excel
    buscar.addEventListener('input', () => {
      const q = plano(buscar.value.trim());
      for (const f of filas) { const n = nombres[+f.dataset.i]; f.hidden = !!q && !plano(n).includes(q); caja(f).checked = q ? !f.hidden : !filtro || filtro.has(n); }
      revisar();
    });
    menu.addEventListener('change', e => { if (e.target === todo) for (const f of filas) if (!f.hidden) caja(f).checked = todo.checked; revisar(); });
    menu.addEventListener('submit', e => {
      e.preventDefault();
      const si = filas.filter(f => caja(f).checked).map(f => nombres[+f.dataset.i]);
      if (!si.length) return;
      filtro = si.length === nombres.length ? null : new Set(si);
      cerrarMenu(); lista.scrollTop = 0; pintar(); document.querySelector('[data-filtro]')?.focus({ preventScroll: true });
    });
    revisar(); buscar.focus();
  }
  document.addEventListener('pointerdown', e => { if (menu && !menu.contains(e.target) && !e.target.closest('[data-filtro]')) cerrarMenu(); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && menu) { e.preventDefault(); cerrarMenu(true); } });
  addEventListener('resize', () => cerrarMenu());

  // ------------------------------------------------------------ eventos
  document.addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return;
    const p = b.dataset;
    if (p.cliente) { sel.clientes = +p.cliente; verTotal = false; abiertos.clear(); panel.scrollTop = 0; pintar(); }
    else if (p.inc) {
      const c = +p.c, cambios = {};
      for (const w of semanasVer()) if (d.sug.some(s => s[0] === c && s[2] === w)) cambios[`inc|${d.clientes[c].nombre}|${d.semanas[w].sat}`] = p.inc === '1';
      sel.clientes = c; guardar(cambios);
    }
    else if (p.regresar !== undefined) { const ws = semanasVer(), cambios = {}; for (const s of d.sug) if (s[0] === sel.clientes && ws.includes(s[2]) && aj[claveCaja(s)] !== undefined) cambios[claveCaja(s)] = null; guardar(cambios); }
    else if (p.otra !== undefined) cargar('Leyendo…');
    else if (p.filtro !== undefined) { if (menu) cerrarMenu(true); else abrirMenu(b); }
    else if (p.cancelar !== undefined) cerrarMenu(true);
    else if (p.flores !== undefined) { verTotal = !verTotal; pintar(); }
    else if (p.abre !== undefined) { const n = [...new Set(d.sug.filter(s => s[0] === sel.clientes && semanasVer().includes(s[2])).map(s => s[1]))][+p.abre]; if (!abiertos.delete(n)) abiertos.add(n); pintar(); }
    else if (p.quitar !== undefined) { filtro = null; pintar(); }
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
    } else if (i.name === 'ver') { rango = null; if (consulta() === d.q || (i.value === 'otra' && !form.otra.value)) { rangoOk = null; pintar(); } else cargar('Leyendo…'); if (i.value === 'otra') form.otra.focus(); }
    else if (i.name === 'desde' || i.name === 'hasta') {
      const s = satsVer(), b = satsBase(); rango = i.name === 'desde' ? [i.value, s[s.length - 1]] : [s[0], i.value];
      if (rango[0] === b[0] && rango[1] === b[b.length - 1]) rango = null;
      if (consulta() === d.q) { rangoOk = rango; pintar(); } else cargar('Leyendo…');
    }
    else if (i.name === 'mostrar') { lista.scrollTop = 0; pintar(); }
    else if (i.name === 'otra') { rango = null; cargar('Leyendo…'); }
    else if (['base', 'tipo'].includes(i.name)) cargar('Leyendo…');
  });
  form.addEventListener('submit', e => e.preventDefault());
  lista.innerHTML = '<p class="vacio">Leyendo pedidos e historial…</p>';
  cargar();
})();
