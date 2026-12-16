// ============================================================================
// Dashboards (ventana encima de la hoja). La receta (dashOps.js) se guarda en ESTA PC (localStorage):
// abrir uno lo calcula con los datos de ese momento, sin costo de IA. Si hay simulación, la incluye.
// ============================================================================
(function () {
  const App = () => window.MauriApp;
  const STORE = 'reunion123_dashboards';
  const COLORS = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'];
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]));
  const fmt = x => (typeof x === 'number' ? x.toLocaleString('es-MX', { maximumFractionDigits: 2 }) : (x == null ? '—' : String(x)));
  const short = x => { const a = Math.abs(x); return a >= 1e6 ? (x / 1e6).toLocaleString('es-MX', { maximumFractionDigits: 1 }) + 'M' : a >= 1e3 ? (x / 1e3).toLocaleString('es-MX', { maximumFractionDigits: 1 }) + 'k' : fmt(x); };

  function list() { try { return JSON.parse(localStorage.getItem(STORE) || '[]'); } catch (e) { return []; } }
  function saveList(arr) { try { localStorage.setItem(STORE, JSON.stringify(arr.slice(0, 50))); } catch (e) { App()?.toast('No se pudo guardar el dashboard en esta PC', true); } }
  function save(spec, id) {
    const arr = list();
    const now = new Date().toISOString();
    const i = id ? arr.findIndex(d => d.id === id) : -1;
    if (i >= 0) { arr[i] = { ...arr[i], titulo: spec.titulo || arr[i].titulo, spec, actualizado: now }; saveList(arr); return arr[i].id; }
    const nid = 'd' + Date.now().toString(36);
    arr.unshift({ id: nid, titulo: spec.titulo || 'Dashboard', spec, creado: now, actualizado: now });
    saveList(arr);
    return nid;
  }
  function remove(id) { saveList(list().filter(d => d.id !== id)); if (current && current.id === id) close(); }
  function rename(id, titulo) { const arr = list(); const d = arr.find(x => x.id === id); if (d) { d.titulo = titulo; d.spec.titulo = titulo; saveList(arr); } if (current && current.id === id) { current.spec.titulo = titulo; win.querySelector('.dash-title').textContent = titulo; } }

  // ---- datos: hoja del libro abierto (con simulación), de la copia en memoria, o del servidor ----
  const fetched = new Map(); // `${libro}|${hoja}` -> { at, sheet }
  async function loadSheets(spec) {
    const app = App();
    const need = new Set();
    for (const w of spec.widgets || []) if (w.tipo !== 'texto' && w.libro && w.hoja) need.add(`${w.libro}|${w.hoja}`);
    const out = new Map();
    await Promise.all([...need].map(async k => {
      const [libro, hoja] = k.split('|');
      const book = libro === app.getWorkbookKey() ? app.getWorkbook() : app.getCachedWorkbook(libro);
      if (book && book.sheets && book.sheets[hoja]) { out.set(k, book.sheets[hoja]); return; }
      const f = fetched.get(k);
      if (f && Date.now() - f.at < 60000) { out.set(k, f.sheet); return; }
      const res = await fetch(`/api/sheet?wb=${encodeURIComponent(libro)}&name=${encodeURIComponent(hoja)}`, { cache: 'no-store' });
      if (!res.ok) return;
      const sheet = await res.json();
      fetched.set(k, { at: Date.now(), sheet });
      out.set(k, sheet);
    }));
    return (libro, hoja) => out.get(`${libro}|${hoja}`) || null;
  }

  // ---- gráficas (SVG a mano): barras agrupadas (<=3 series) o apiladas, y líneas ----
  function niceStep(v) { if (v <= 0) return 1; const p = Math.pow(10, Math.floor(Math.log10(v))); const n = v / p; return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * p; }
  // W = ancho real en pixeles (el SVG no se estira: el texto queda del mismo tamaño)
  function chartSvg(r, W) {
    W = Math.max(280, Math.round(W || 600));
    const H = 240, L = 52, R = 10, T = 12, B = 46;
    const cats = r.filas.map(f => f[0]);
    const n = cats.length, S = r.series.length;
    if (!n) return '<div class="dash-empty">Sin datos con esos filtros</div>';
    const stacked = r.tipo === 'barras' && S > 3;
    const vals = r.filas.map(f => f.slice(1).map(x => x || 0));
    let lo = 0, hi = 0;
    for (const row of vals) {
      if (stacked) { hi = Math.max(hi, row.reduce((s, x) => s + Math.max(0, x), 0)); lo = Math.min(lo, row.reduce((s, x) => s + Math.min(0, x), 0)); }
      else for (const x of row) { hi = Math.max(hi, x); lo = Math.min(lo, x); }
    }
    const step = niceStep(((hi - lo) || Math.abs(hi) || 1) / 4);
    lo = Math.floor(lo / step) * step; hi = Math.ceil(hi / step) * step;
    if (hi === lo) hi = lo + step;
    const pw = W - L - R, ph = H - T - B;
    const y = v => T + ph - ((v - lo) / (hi - lo)) * ph;
    const band = pw / n;
    let g = '';
    for (let v = lo; v <= hi + step / 2; v += step) {
      g += `<line x1="${L}" x2="${W - R}" y1="${y(v)}" y2="${y(v)}" class="dash-grid"/><text x="${L - 6}" y="${y(v) + 4}" text-anchor="end" class="dash-axis">${short(v)}</text>`;
    }
    const every = Math.ceil(n / Math.max(4, Math.floor(pw / 44)));
    cats.forEach((c, i) => {
      if (i % every) return;
      const label = String(c).length > 12 ? String(c).slice(0, 11) + '…' : c;
      g += `<text x="${L + band * i + band / 2}" y="${H - B + 16}" text-anchor="middle" class="dash-axis">${esc(label)}</text>`;
    });
    if (r.eje) g += `<text x="${L + pw / 2}" y="${H - 6}" text-anchor="middle" class="dash-axis dash-axis-title">${esc(r.eje)}</text>`;
    let marks = '';
    if (r.tipo === 'barras') {
      cats.forEach((c, i) => {
        const x0 = L + band * i;
        if (stacked) {
          let up = 0, down = 0;
          vals[i].forEach((v, s) => {
            if (!v) return;
            const from = v >= 0 ? up : down, to = from + v;
            if (v >= 0) up = to; else down = to;
            const yTop = y(Math.max(from, to)), h = Math.max(1, Math.abs(y(from) - y(to)) - 2);
            marks += `<rect x="${x0 + band * 0.15}" y="${yTop + 1}" width="${band * 0.7}" height="${h}" rx="2" fill="${COLORS[s % 8]}" data-tip="${esc(`${c} · ${r.series[s]}: ${fmt(v)}`)}"/>`;
          });
        } else {
          const bw = Math.min(28, (band * 0.75) / S);
          const start = x0 + (band - bw * S - 2 * (S - 1)) / 2;
          vals[i].forEach((v, s) => {
            const yTop = y(Math.max(0, v)), h = Math.max(v ? 1 : 0, Math.abs(y(0) - y(v)));
            marks += `<rect x="${start + s * (bw + 2)}" y="${yTop}" width="${bw}" height="${h}" rx="${Math.min(4, bw / 2)}" fill="${COLORS[s % 8]}" data-tip="${esc(`${c} · ${r.series[s]}: ${fmt(v)}`)}"/>`;
          });
        }
        marks += `<rect x="${x0}" y="${T}" width="${band}" height="${ph}" fill="transparent" class="dash-hit" data-tip="${esc(`${c}\n` + r.series.map((s, k) => `${s}: ${fmt(r.filas[i][k + 1])}`).join('\n'))}"/>`;
      });
    } else {
      r.series.forEach((s, k) => {
        const pts = vals.map((row, i) => `${L + band * i + band / 2},${y(row[k])}`).join(' ');
        marks += `<polyline points="${pts}" fill="none" stroke="${COLORS[k % 8]}" stroke-width="2" stroke-linejoin="round"/>`;
        if (n <= 40) vals.forEach((row, i) => { marks += `<circle cx="${L + band * i + band / 2}" cy="${y(row[k])}" r="4" fill="${COLORS[k % 8]}" stroke="#fff" stroke-width="2"/>`; });
      });
      cats.forEach((c, i) => { marks += `<rect x="${L + band * i}" y="${T}" width="${band}" height="${ph}" fill="transparent" class="dash-hit" data-tip="${esc(`${c}\n` + r.series.map((s, k) => `${s}: ${fmt(r.filas[i][k + 1])}`).join('\n'))}"/>`; });
    }
    if (lo < 0) g += `<line x1="${L}" x2="${W - R}" y1="${y(0)}" y2="${y(0)}" class="dash-zero"/>`;
    const legend = S >= 2 ? `<div class="dash-legend">${r.series.map((s, k) => `<span><i style="background:${COLORS[k % 8]}"></i>${esc(s)}</span>`).join('')}</div>` : '';
    return `${legend}<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" class="dash-svg" role="img">${g}${marks}</svg>`;
  }
  function tableHtml(r) {
    if (!r.filas.length) return '<div class="dash-empty">Sin datos con esos filtros</div>';
    return `<div class="dash-tablewrap"><table class="dash-table"><tr><th>${esc(r.eje || '')}</th>${r.series.map(s => `<th>${esc(s)}</th>`).join('')}</tr>${r.filas.map(f => `<tr><td>${esc(f[0])}</td>${f.slice(1).map(x => `<td class="num">${fmt(x)}</td>`).join('')}</tr>`).join('')}</table></div>`;
  }
  function mdLite(t) { return esc(t).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/\n/g, '<br>'); }

  // ancho disponible para la gráfica de un widget (rejilla de 1 o 2 columnas)
  function chartWidth(wide) {
    const bw = (win && win.querySelector('.dash-body').clientWidth) || 800;
    const inner = bw - 24;
    const cols = Math.max(1, Math.floor((inner + 12) / (380 + 12)));
    return (wide ? inner : (inner - 12 * (cols - 1)) / cols) - 26;
  }
  function widgetHtml(w, r, err) {
    const wide = w.ancho === 2 || (r && r.tipo === 'tabla' && r.series.length > 3) ? ' dash-wide' : '';
    const head = `<div class="dash-wtitle">${esc((r && r.titulo) || w.titulo || '')}</div>`;
    if (err) return `<div class="dash-w${wide}">${head}<div class="dash-err">⚠ ${esc(err)}</div></div>`;
    if (r.tipo === 'texto') return `<div class="dash-w${wide}">${head}<div class="dash-text">${mdLite(r.texto)}</div></div>`;
    if (r.tipo === 'numero') return `<div class="dash-w dash-kpis${wide}">${head}<div class="dash-kpirow">${r.valores.map(v => `<div class="dash-kpi"><div class="dash-kpi-v">${fmt(v.valor)}</div><div class="dash-kpi-l">${esc(v.nombre)}</div></div>`).join('')}</div></div>`;
    const note = r.recortado ? `<div class="dash-note">${esc(r.recortado)}</div>` : '';
    if (r.tipo === 'tabla') return `<div class="dash-w${wide}">${head}${tableHtml(r)}${note}</div>`;
    return `<div class="dash-w${wide}">${head}<div class="dash-chart">${chartSvg(r, chartWidth(!!wide))}</div><details class="dash-asTable"><summary>Ver como tabla</summary>${tableHtml(r)}</details>${note}</div>`;
  }

  // ---- ventana ----
  let win = null, current = null, timer = null;
  function ensureWin() {
    if (win) return win;
    win = document.createElement('div');
    win.className = 'dash-win no-print';
    win.innerHTML = `<div class="dash-head"><span class="dash-title"></span><span class="dash-when"></span><span class="dash-btns"><button type="button" data-refresh title="Volver a calcular con los datos de ahora">Actualizar</button><button type="button" data-max title="Agrandar">⤢</button><button type="button" data-close title="Cerrar">✕</button></span></div><div class="dash-body"></div><div class="dash-tip" hidden></div>`;
    document.body.appendChild(win);
    win.querySelector('[data-close]').addEventListener('click', close);
    win.querySelector('[data-refresh]').addEventListener('click', () => render());
    win.querySelector('[data-max]').addEventListener('click', () => { win.classList.toggle('dash-max'); render(); });
    // mover la ventana desde el encabezado
    const head = win.querySelector('.dash-head');
    head.addEventListener('mousedown', e => {
      if (e.target.closest('button') || win.classList.contains('dash-max')) return;
      const r = win.getBoundingClientRect(), dx = e.clientX - r.left, dy = e.clientY - r.top;
      const move = ev => { win.style.left = Math.max(0, Math.min(window.innerWidth - 120, ev.clientX - dx)) + 'px'; win.style.top = Math.max(0, Math.min(window.innerHeight - 40, ev.clientY - dy)) + 'px'; win.style.right = 'auto'; };
      const up = () => { window.removeEventListener('mousemove', move); window.removeEventListener('mouseup', up); };
      window.addEventListener('mousemove', move); window.addEventListener('mouseup', up);
      e.preventDefault();
    });
    const tip = win.querySelector('.dash-tip');
    win.addEventListener('mousemove', e => {
      const t = e.target.closest('[data-tip]');
      if (!t) { tip.hidden = true; return; }
      tip.textContent = t.getAttribute('data-tip');
      tip.hidden = false;
      const wr = win.getBoundingClientRect();
      tip.style.left = Math.min(wr.width - 220, e.clientX - wr.left + 14) + 'px';
      tip.style.top = (e.clientY - wr.top + 14) + 'px';
    });
    win.addEventListener('mouseleave', () => { tip.hidden = true; });
    // al cambiar el tamaño de la ventana, las gráficas se vuelven a dibujar a su ancho
    let lastW = 0, rt = null;
    new ResizeObserver(() => {
      const bw = win.querySelector('.dash-body').clientWidth;
      if (!current || win.hidden || Math.abs(bw - lastW) < 30) return;
      lastW = bw; clearTimeout(rt); rt = setTimeout(() => render(), 200);
    }).observe(win);
    ['keydown', 'keyup', 'keypress', 'paste', 'copy', 'mousedown', 'wheel'].forEach(t => win.addEventListener(t, e => e.stopPropagation()));
    return win;
  }
  async function render() {
    if (!current) return;
    const body = win.querySelector('.dash-body');
    win.querySelector('.dash-title').textContent = current.spec.titulo || 'Dashboard';
    let sheetOf;
    try { sheetOf = await loadSheets(current.spec); } catch (e) { body.innerHTML = `<div class="dash-err">⚠ No se pudieron leer los datos</div>`; return; }
    if (!current) return;
    body.innerHTML = (current.spec.widgets || []).map(w => {
      try { return widgetHtml(w, window.DashOps.computeWidget(w, sheetOf)); } catch (e) { return widgetHtml(w, null, e.message); }
    }).join('');
    const sim = window.MauriSim && window.MauriSim.active() ? ' · incluye la simulación' : '';
    win.querySelector('.dash-when').textContent = `Datos de las ${new Date().toLocaleTimeString('es-MX', { hour: '2-digit', minute: '2-digit' })}${sim}`;
  }
  function open(spec, id) {
    ensureWin();
    current = { spec, id };
    win.hidden = false;
    render();
    clearInterval(timer);
    timer = setInterval(() => { if (!win.hidden && !document.hidden) render(); }, 60000);
  }
  function close() { if (win) win.hidden = true; current = null; clearInterval(timer); }

  window.MauriDash = {
    list, save, remove, rename, open, close,
    openSaved(id) { const d = list().find(x => x.id === id); if (d) open(d.spec, d.id); },
    // del asistente: nuevo, o reemplaza el que está abierto
    fromAgent(spec, replaceOpen) {
      const id = save(spec, replaceOpen && current ? current.id : null);
      open(spec, id);
      return id;
    },
    openSpec: () => (current ? { id: current.id, spec: current.spec } : null)
  };
})();
