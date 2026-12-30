// ============================================================================
// HISTORIAL POSCO (2025, 2026): hojas ocultas de solo lectura
//   Son ~200 mil renglones que no cambian. No van dentro del libro (cada PC tendría que bajarlos al
//   abrir Reunion): viven en la tabla posco_historial y solo se piden los renglones que se ven.
//   Se abren con clic derecho en una pestaña -> Mostrar "POSCO 2025" (app.js).
// ============================================================================
(function () {
  const FILA_PX = 22;   // igual que en styles.css
  const BLOQUE = 200;   // renglones por petición
  const EXTRA = 12;     // renglones de más arriba y abajo
  const COLS = [
    ['Distribuidor', 170], ['Cust Name', 210], ['No.', 190], ['CATEGORIA', 90], ['FLOR', 150], ['Flor Color', 110],
    ['Descripcion', 260], ['Load Date', 86], ['#cajas', 60, 1], ['Prod', 60, 1], ['Term', 60, 1], ['#Ramos', 70, 1],
    ['Ramos/Cajas', 88, 1], ['txr_orden', 74, 1], ['Total Tallos', 88, 1], ['Fecha Produccion', 116], ['Caja', 60],
    ['Linea', 50, 1], ['Horas', 60, 1]
  ];
  const num = n => Number(n).toLocaleString('en-US');
  const esc = v => String(v ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const $ = s => dlg.querySelector(s);
  let anios = [];
  let dlg = null, caja = null, cuerpo = null;
  let anio = null, total = 0, bloques = new Map(), pedidos = null, serie = 0, espera = null;

  fetch('/api/historial/anios').then(r => (r.ok ? r.json() : [])).then(l => { anios = l; }).catch(() => {});

  function crear() {
    dlg = document.createElement('dialog');
    dlg.className = 'hist-dlg no-print';
    dlg.setAttribute('aria-labelledby', 'histTitulo');
    dlg.innerHTML = `
      <div class="hist-barra">
        <h1 id="histTitulo"></h1>
        <span class="hist-solo">Solo lectura</span>
        <input type="search" class="hist-buscar" autofocus autocomplete="off" aria-label="Buscar en el historial"
          placeholder="Buscar cliente, flor, pedido o fecha (2026-02)">
        ${['Pedido', 'Estimado', 'Muestra'].map(t => `<label><input type="checkbox" value="${t}" checked> ${t}s</label>`).join('')}
        <span class="hist-total" role="status"></span>
        <form method="dialog"><button class="hist-cerrar">Cerrar</button></form>
      </div>
      <div class="hist-caja" tabindex="0" role="region" aria-labelledby="histTitulo">
        <table style="width:${64 + 76 + COLS.reduce((a, c) => a + c[1], 0)}px">
          <colgroup><col style="width:64px"><col style="width:76px">${COLS.map(c => `<col style="width:${c[1]}px">`).join('')}</colgroup>
          <thead><tr><th scope="col">Fila</th><th scope="col">Tipo</th>${COLS.map(c => `<th scope="col"${c[2] ? ' class="n"' : ''}>${c[0]}</th>`).join('')}</tr></thead>
          <tbody></tbody>
        </table>
      </div>`;
    document.body.appendChild(dlg);
    caja = $('.hist-caja'); cuerpo = $('tbody');
    // los atajos de la hoja (escribir, copiar, pegar, flechas) no deben enterarse de lo que pasa aquí
    ['keydown', 'keyup', 'keypress', 'paste', 'copy', 'cut', 'mousedown', 'wheel', 'contextmenu'].forEach(t => dlg.addEventListener(t, e => e.stopPropagation()));
    let cuadro = 0;
    caja.addEventListener('scroll', () => { if (!cuadro) cuadro = requestAnimationFrame(() => { cuadro = 0; pintar(); }); }, { passive: true });
    new ResizeObserver(() => pintar()).observe(caja);
    $('.hist-buscar').addEventListener('input', () => { clearTimeout(espera); espera = setTimeout(buscar, 250); });
    dlg.querySelectorAll('input[type=checkbox]').forEach(c => c.addEventListener('change', buscar));
    // este aviso puede llegar tarde, ya abierta otra vez: entonces no se borra nada
    dlg.addEventListener('close', () => { if (dlg.open) return; clearTimeout(espera); serie++; if (pedidos) pedidos.abort(); bloques.clear(); cuerpo.innerHTML = ''; });
  }

  // filtro nuevo: se olvidan los renglones y se cancela lo que venía en camino
  function buscar() {
    serie++;
    if (pedidos) pedidos.abort();
    pedidos = new AbortController();
    bloques = new Map(); total = 0;
    caja.scrollTop = 0;
    $('.hist-total').textContent = 'Buscando…';
    cuerpo.innerHTML = '';
    pedir(0);
  }

  async function pedir(b) {
    if (bloques.has(b)) return;
    bloques.set(b, null);
    const mia = serie;
    const tipos = [...dlg.querySelectorAll('input[type=checkbox]:checked')].map(c => c.value);
    const q = new URLSearchParams({ anio, desde: b * BLOQUE, n: BLOQUE, q: $('.hist-buscar').value.trim(), tipos: tipos.join(',') });
    try {
      const r = await fetch(`/api/historial?${q}`, { signal: pedidos.signal });
      if (!r.ok) throw new Error();
      const d = await r.json();
      if (mia !== serie) return;
      bloques.set(b, d.filas);
      if (d.total !== undefined) {
        total = d.total;
        $('.hist-total').textContent = total ? `${num(total)} renglones · ${num(d.tallos)} tallos` : 'Nada con ese filtro';
      }
      pintar();
    } catch (e) {
      if (mia !== serie || e.name === 'AbortError') return;
      bloques.delete(b);
      $('.hist-total').textContent = 'No se pudo leer. Cierra y vuelve a abrir.';
    }
  }

  function pintar() {
    if (!dlg.open || !total) return;
    const alto = caja.clientHeight;
    const ini = Math.max(0, Math.floor(caja.scrollTop / FILA_PX) - EXTRA);
    const fin = Math.min(total, Math.ceil((caja.scrollTop + alto) / FILA_PX) + EXTRA);
    let html = ini ? `<tr aria-hidden="true" style="height:${ini * FILA_PX}px"><td colspan="${COLS.length + 2}"></td></tr>` : '';
    for (let i = ini; i < fin; i++) {
      const b = Math.floor(i / BLOQUE);
      const f = bloques.get(b) && bloques.get(b)[i - b * BLOQUE];
      if (!f) { pedir(b); html += `<tr><td class="hist-carga" colspan="${COLS.length + 2}">Cargando…</td></tr>`; continue; }
      html += `<tr><th scope="row">${f[0]}</th><td class="t-${esc(f[1])}">${esc(f[1])}</td>${COLS.map((c, j) => {
        const v = f[j + 2];
        return c[2] ? `<td class="n">${typeof v === 'number' ? num(v) : esc(v)}</td>` : `<td title="${esc(v)}">${esc(v)}</td>`;
      }).join('')}</tr>`;
    }
    if (fin < total) html += `<tr aria-hidden="true" style="height:${(total - fin) * FILA_PX}px"><td colspan="${COLS.length + 2}"></td></tr>`;
    cuerpo.innerHTML = html;
  }

  window.HistorialPosco = {
    anios: () => anios.map(a => a.anio),
    abrir(a) {
      if (!dlg) crear();
      anio = Number(a);
      $('#histTitulo').textContent = `POSCO ${anio}`;
      $('.hist-buscar').value = '';
      dlg.querySelectorAll('input[type=checkbox]').forEach(c => { c.checked = true; });
      if (!dlg.open) dlg.showModal();
      buscar();
    }
  };
})();
