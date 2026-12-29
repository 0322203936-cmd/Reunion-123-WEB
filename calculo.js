'use strict';
// Cálculos libres del asistente: corre programas de Python que escribe el asistente en un contenedor
// de Docker desechable y encerrado. Solo ve una COPIA de los datos (en lectura): no ve el código, el .env,
// la base de datos ni los otros sistemas, no tiene internet y todo lo que escribe se borra al terminar.
// Imagen: "reunion-calculo:1" (es la frappe/bench que ya estaba en esta PC, con otro nombre; solo se usa su
// Python). Si falta: docker tag frappe/bench:latest reunion-calculo:1
const { spawn, execFile } = require('child_process');
const crypto = require('crypto');
const fs = require('fs');
const os = require('os');
const path = require('path');

const IMAGEN = process.env.CALCULO_IMAGEN || 'reunion-calculo:1';
const DOCKER_WIN = 'C:\\Program Files\\Docker\\Docker\\resources\\bin\\docker.exe';
const DOCKER = fs.existsSync(DOCKER_WIN) ? DOCKER_WIN : 'docker';
const PYTHON = process.env.CALCULO_PYTHON || '/usr/bin/python3';
const RAIZ = path.join(os.tmpdir(), 'reunion-calculo');
const TIMEOUT_MS = 120 * 1000;
const MAX_SALIDA = 20000;
const MAX_A_LA_VEZ = 2;

const AYUDA_PY = `import json, os
_D = os.path.dirname(os.path.abspath(__file__))
def hojas():
    "lista de hojas: libro, hoja, oculta, filas, fila_encabezado, encabezados {letra: nombre}"
    with open(os.path.join(_D, 'indice.json'), encoding='utf-8') as f: return json.load(f)
def _abre(libro, hoja):
    n = lambda s: ' '.join(str(s).split()).upper()
    for h in hojas():
        if h['libro'] == libro and n(h['hoja']) == n(hoja):
            with open(os.path.join(_D, h['archivo']), encoding='utf-8') as f: return h, json.load(f)
    raise KeyError('No existe la hoja %s en %s' % (hoja, libro))
def celdas(libro, hoja):
    "toda la hoja como lista de filas (listas); celdas[0] es la fila 1, columna 0 = A"
    return _abre(libro, hoja)[1]
def filas(libro, hoja, encabezado=None):
    "lista de dict {encabezado: valor}; '_fila' = numero de fila. Un encabezado repetido lleva su letra: 'Req (F)'"
    h, g = _abre(libro, hoja)
    hr = encabezado or h['fila_encabezado']
    cab = [str(x).strip() if x not in (None, '') else '' for x in (g[hr - 1] if len(g) >= hr else [])]
    def letra(i):
        s = ''; i += 1
        while i: i, r = divmod(i - 1, 26); s = chr(65 + r) + s
        return s
    cab = [(c if cab.count(c) == 1 else '%s (%s)' % (c, letra(i))) if c else letra(i) for i, c in enumerate(cab)]
    out = []
    for i, r in enumerate(g[hr:], hr + 1):
        if any(v not in (None, '') for v in r):
            d = {c: (r[j] if j < len(r) else None) for j, c in enumerate(cab)}
            d['_fila'] = i
            out.append(d)
    return out
`;

const pausa = () => new Promise(r => setImmediate(r));
let armando = null; // { clave, promesa }: dos preguntas a la vez arman la copia una sola vez

// copia de los libros para esa versión de los datos (se reusa mientras no cambien)
async function copiaDatos(ctx, h) {
  const rev = String(ctx.rev ? ctx.rev() : Date.now());
  const clave = crypto.createHash('sha256').update(rev + AYUDA_PY).digest('hex').slice(0, 16);
  const dir = path.join(RAIZ, clave);
  if (fs.existsSync(path.join(dir, 'indice.json'))) { try { fs.utimesSync(dir, new Date(), new Date()); } catch (e) { /* igual sirve */ } return dir; }
  if (armando && armando.clave === clave) return armando.promesa;
  const promesa = (async () => {
    const tmp = `${dir}.${crypto.randomBytes(4).toString('hex')}.tmp`;
    fs.mkdirSync(tmp, { recursive: true });
    const indice = [];
    for (const libro of ['reunion', 'rvp', 'cosecha']) {
      const book = await ctx.loadBook(libro);
      for (const [hoja, sh] of Object.entries((book && book.sheets) || {})) {
        const hr = h.headerRow(sh);
        const enc = h.headersOf(sh, hr);
        const grid = [];
        for (const k in sh.cells || {}) {
          const m = /^([A-Z]+)(\d+)$/.exec(k);
          if (!m) continue;
          const v = h.shown(sh.cells[k], +m[2] > hr ? enc[m[1]] : '');
          if (v == null) continue;
          const fila = grid[+m[2] - 1] || (grid[+m[2] - 1] = []);
          fila[h.colToNum(m[1]) - 1] = v;
        }
        for (let i = 0; i < grid.length; i++) if (!grid[i]) grid[i] = [];
        const archivo = `h${indice.length}.json`;
        fs.writeFileSync(path.join(tmp, archivo), JSON.stringify(grid));
        indice.push({ libro, hoja, oculta: !!sh.hidden, archivo, filas: grid.length, fila_encabezado: hr, encabezados: enc });
        await pausa(); // que los demás no esperen mientras se copia
      }
    }
    fs.writeFileSync(path.join(tmp, 'reunion.py'), AYUDA_PY);
    fs.writeFileSync(path.join(tmp, 'indice.json'), JSON.stringify(indice));
    fs.renameSync(tmp, dir);
    limpiar(dir);
    return dir;
  })();
  armando = { clave, promesa };
  try { return await promesa; } finally { if (armando && armando.promesa === promesa) armando = null; }
}

// deja las 3 copias más nuevas; las demás solo si ya tienen más de 15 minutos sin uso
function limpiar(actual) {
  try {
    const viejas = fs.readdirSync(RAIZ).map(n => path.join(RAIZ, n))
      .map(p => ({ p, t: fs.statSync(p).mtimeMs })).sort((a, b) => b.t - a.t).slice(3)
      .filter(x => x.p !== actual && Date.now() - x.t > 15 * 60 * 1000);
    for (const x of viejas) fs.rmSync(x.p, { recursive: true, force: true });
  } catch (e) { /* se intenta la próxima vez */ }
}

let corriendo = 0;
const fila = [];
const turno = () => (corriendo < MAX_A_LA_VEZ ? (corriendo++, Promise.resolve()) : new Promise(r => fila.push(r)));
const liberar = () => { const s = fila.shift(); if (s) s(); else corriendo--; };

function argumentos(nombre, dir) {
  return ['run', '--rm', '-i', '--name', nombre, '--pull', 'never',
    '--network', 'none', '--read-only', '--tmpfs', '/tmp:rw,size=256m', '--workdir', '/tmp',
    '--user', '65534:65534', '--cap-drop', 'ALL', '--security-opt', 'no-new-privileges',
    '--memory', '1g', '--memory-swap', '1g', '--cpus', '2', '--pids-limit', '64',
    '--mount', `type=bind,source=${dir},target=/datos,readonly`,
    '--env', 'PYTHONPATH=/datos', '--env', 'PYTHONDONTWRITEBYTECODE=1', '--env', 'HOME=/tmp',
    '--entrypoint', PYTHON, IMAGEN, '-'];
}
async function correr(codigo, ctx, h, timeoutMs = TIMEOUT_MS) {
  if (!String(codigo || '').trim()) throw new Error('Falta el código');
  if (String(codigo).length > 60000) throw new Error('El programa es demasiado largo');
  await turno();
  try {
    const dir = await copiaDatos(ctx, h);
    const nombre = `reunion-calculo-${crypto.randomBytes(6).toString('hex')}`;
    return await new Promise(resolve => {
      const p = spawn(DOCKER, argumentos(nombre, dir), { windowsHide: true });
      let out = '', err = '', vencio = false;
      p.stdout.on('data', d => { if (out.length <= MAX_SALIDA) out += d; });
      p.stderr.on('data', d => { err = (err + d).slice(-6000); });
      const timer = setTimeout(() => { vencio = true; execFile(DOCKER, ['kill', nombre], { windowsHide: true }, () => p.kill()); }, timeoutMs);
      p.on('error', e => { err += e.message; });
      p.stdin.on('error', () => {});
      p.on('close', code => {
        clearTimeout(timer);
        if (vencio) return resolve({ error: `El programa tardó más de ${Math.round(timeoutMs / 1000)} s y se detuvo. Hazlo más directo.`, salida: out.slice(0, 2000) });
        if (code === 125 || code === null || /docker daemon|error during connect/i.test(err)) {
          console.error(' Asistente: no se pudo usar Docker para calcular:', err.trim().slice(0, 300));
          return resolve({ error: 'El espacio de cálculo no está disponible ahora. Contesta con las otras herramientas (sumar, leer_rango, plan_faltantes...).' });
        }
        const r = { salida: out.length > MAX_SALIDA ? out.slice(0, MAX_SALIDA) + ' …(recortado: imprime menos)' : out };
        if (code) r.error = err.trim().slice(-3000) || `Terminó con código ${code}`;
        else if (!out.trim()) r.aviso = 'No imprimió nada: usa print().';
        resolve(r);
      });
      p.stdin.end(String(codigo));
    });
  } finally { liberar(); }
}

module.exports = { correr };
