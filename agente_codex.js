'use strict';
// Asistente (icono de chat) con Codex en lugar de la API de Claude. Se activa con AGENTE_MOTOR=codex en .env.
// Usa la cuenta de ChatGPT con la que se inició sesión en Codex en ESTE servidor (carpeta CODEX_HOME_REUNION),
// con las mismas instrucciones y herramientas que agente.js:
//   - codex_mcp.js le da a Codex las herramientas y las ejecuta pidiéndoselas a este servidor
//     (POST /api/agente/herramienta, solo desde la misma máquina y con una clave por pregunta), así leen los
//     libros en vivo y las simulaciones / dashboards regresan a la pantalla de quien preguntó.
//   - Codex corre SIN consola (shell_tool apagado), en solo lectura y sin el resto de sus extras
//     (navegador, plugins, imágenes...): solo puede usar las herramientas de Reunion.
//   - No recibe las variables de .env (contraseñas, base de datos, API keys).
// Instalar en el servidor: npm install -g --prefix %USERPROFILE%\tools\codex @openai/codex
// Iniciar sesión (una vez): set CODEX_HOME=%USERPROFILE%\.codex-reunion && codex login

const { spawn, execFile } = require('child_process');
const crypto = require('crypto');
const fs = require('fs');
const os = require('os');
const path = require('path');
const Agente = require('./agente');

const CODEX_JS = process.env.CODEX_JS || path.join(os.homedir(), 'tools', 'codex', 'node_modules', '@openai', 'codex', 'bin', 'codex.js');
const CODEX_HOME = process.env.CODEX_HOME_REUNION || path.join(os.homedir(), '.codex-reunion');
const MODEL = process.env.CODEX_MODEL || 'gpt-5.6-luna';
const EFFORT = process.env.CODEX_EFFORT || 'low';
const TIMEOUT_MS = 4 * 60 * 1000;
const MAX_A_LA_VEZ = 3; // preguntas de Codex al mismo tiempo; las demás esperan su turno
const APAGADOS = ['shell_tool', 'apps', 'plugins', 'browser_use', 'browser_use_external', 'computer_use',
  'image_generation', 'in_app_browser', 'remote_plugin', 'multi_agent'];
const ENV_PERMITIDAS = ['PATH', 'Path', 'SYSTEMROOT', 'SystemRoot', 'WINDIR', 'COMSPEC', 'USERPROFILE', 'HOMEDRIVE', 'HOMEPATH',
  'HOME', 'APPDATA', 'LOCALAPPDATA', 'TEMP', 'TMP', 'PROGRAMDATA', 'NUMBER_OF_PROCESSORS', 'PROCESSOR_ARCHITECTURE', 'OS'];
const MCP_SCRIPT = path.join(__dirname, 'codex_mcp.js');
const TOOL_NAMES = new Set(Agente.TOOLS.map(t => t.name));

const sesiones = new Map(); // clave de la pregunta -> ctx (libros, simulaciones de esa pregunta)
let corriendo = 0;
const fila = [];

function enabled() {
  return fs.existsSync(CODEX_JS) && fs.existsSync(path.join(CODEX_HOME, 'auth.json'));
}

// codex_mcp.js -> server.js -> aquí: ejecuta una herramienta para la pregunta de esa clave
async function herramienta(clave, name, input) {
  const ctx = sesiones.get(String(clave || ''));
  if (!ctx) throw Object.assign(new Error('Clave inválida o vencida'), { status: 403 });
  if (!TOOL_NAMES.has(name)) throw new Error(`Herramienta desconocida: ${name}`);
  return Agente.clip(await Agente._runTool(name, input && typeof input === 'object' ? input : {}, ctx));
}

function turno() {
  if (corriendo < MAX_A_LA_VEZ) { corriendo++; return Promise.resolve(); }
  return new Promise(resolve => fila.push(resolve));
}
function liberar() {
  const sig = fila.shift();
  if (sig) sig(); else corriendo--;
}

function matar(p) {
  if (process.platform === 'win32') execFile('taskkill', ['/pid', String(p.pid), '/T', '/F'], () => {});
  else p.kill('SIGKILL');
}

function toml(v) { return JSON.stringify(v); } // cadenas y listas JSON también son TOML válido

function correrCodex(prompt, clave, baseUrl) {
  const vacio = path.join(os.tmpdir(), 'reunion-codex-vacio');
  fs.mkdirSync(vacio, { recursive: true });
  const salida = path.join(os.tmpdir(), `reunion-codex-${clave}.txt`);
  const args = [CODEX_JS, 'exec', '--skip-git-repo-check', '--ephemeral', '--ignore-user-config', '--json',
    '-s', 'read-only', '-C', vacio, '-o', salida, '-m', MODEL,
    '-c', `model_reasoning_effort=${toml(EFFORT)}`,
    '-c', 'approval_policy="never"',
    '-c', 'web_search="disabled"',
    ...APAGADOS.flatMap(f => ['--disable', f]),
    '-c', `mcp_servers.reunion.command=${toml(process.execPath)}`,
    '-c', `mcp_servers.reunion.args=${toml([MCP_SCRIPT])}`,
    '-c', `mcp_servers.reunion.env={REUNION_AGENTE_URL=${toml(baseUrl)}, REUNION_AGENTE_CLAVE=${toml(clave)}}`,
    '-c', 'mcp_servers.reunion.default_tools_approval_mode="approve"',
    '-c', 'mcp_servers.reunion.startup_timeout_sec=60',
    '-c', 'mcp_servers.reunion.tool_timeout_sec=180',
    '-'];
  const env = { CODEX_HOME };
  for (const k of ENV_PERMITIDAS) if (process.env[k] != null) env[k] = process.env[k];
  return new Promise(resolve => {
    const p = spawn(process.execPath, args, { cwd: vacio, env, windowsHide: true });
    let out = '';
    let err = '';
    p.stdout.on('data', d => { out += d; if (out.length > 2e6) out = out.slice(-1e6); });
    p.stderr.on('data', d => { err += d; if (err.length > 2e5) err = err.slice(-1e5); });
    const timer = setTimeout(() => { err += '\n(tiempo agotado)'; matar(p); }, TIMEOUT_MS);
    p.on('error', e => { err += '\n' + e.message; });
    p.on('close', code => {
      clearTimeout(timer);
      let text = '';
      try { text = fs.readFileSync(salida, 'utf8').trim(); } catch (e) { /* sin respuesta */ }
      try { fs.unlinkSync(salida); } catch (e) { /* no existía */ }
      const errores = out.split('\n').map(l => { try { return JSON.parse(l); } catch (e) { return null; } })
        .filter(e => e && (e.type === 'error' || e.type === 'turn.failed'))
        .map(e => e.message || (e.error && e.error.message) || '');
      if (process.env.CODEX_DEBUG_DIR) { // diagnóstico: guarda lo que hizo Codex en esa pregunta
        try { fs.writeFileSync(path.join(process.env.CODEX_DEBUG_DIR, `codex-${Date.now()}.jsonl`), out + '\n--- stderr ---\n' + err); } catch (e) { /* sin diagnóstico */ }
      }
      resolve({ code, text, error: errores.filter(Boolean).pop() || (code ? err.trim().split('\n').pop() : '') });
    });
    p.stdin.end(prompt);
  });
}

// history: [{ role: 'user'|'assistant', text }] (lo que se ve en el chat); la última es la pregunta
async function ask(history, ctx) {
  if (!enabled()) throw Object.assign(new Error('Codex no está instalado o no tiene sesión iniciada en el servidor'), { status: 503 });
  const clean = (Array.isArray(history) ? history : [])
    .filter(m => m && (m.role === 'user' || m.role === 'assistant') && String(m.text || '').trim())
    .slice(-12)
    .map(m => ({ role: m.role, text: String(m.text).slice(0, 6000) }));
  while (clean.length && clean[0].role !== 'user') clean.shift();
  if (!clean.length || clean[clean.length - 1].role !== 'user') throw Object.assign(new Error('Falta la pregunta'), { status: 400 });
  const today = new Intl.DateTimeFormat('es-MX', { timeZone: 'America/Tijuana', weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' }).format(new Date());
  const v = ctx.view;
  const where = (v ? ` El usuario está viendo el libro ${Agente.BOOKS[v.libro] || v.libro}${v.hoja ? `, hoja "${v.hoja}"` : ''}.` : '')
    + (v && v.simulacion && v.simulacion.length ? ` En su pantalla hay una simulación activa: ${v.simulacion.join('; ')}.` : '')
    + (v && v.dashboard ? ` Tiene abierto el dashboard (receta): ${JSON.stringify(v.dashboard).slice(0, 6000)}` : '')
    + Agente.tablaTexto(ctx);
  const pregunta = clean.pop();
  const antes = clean.map(m => `${m.role === 'user' ? 'Usuario' : 'Asistente'}: ${m.text}`).join('\n\n');
  const prompt = `${Agente.SYSTEM}

Consulta los datos SOLO con las herramientas del servidor MCP "reunion" (las mismas descritas arriba). No tienes otra forma de ver los libros. Tu último mensaje es lo que verá el usuario en el chat.
${antes ? `\nConversación hasta ahora:\n${antes}\n` : ''}
[Hoy es ${today}.${where}]
Usuario: ${pregunta.text}`;

  const clave = crypto.randomBytes(24).toString('hex');
  ctx.acciones = [];
  sesiones.set(clave, ctx);
  await turno();
  try {
    const r = await correrCodex(prompt, clave, ctx.baseUrl);
    if (r.text) return { text: r.text, acciones: ctx.acciones };
    const msg = r.error || 'No obtuve respuesta.';
    if (/usage limit/i.test(msg)) {
      const cuando = (msg.match(/try again at ([^.]+(?:\.\d+)?[^.]*)/i) || [])[1];
      return { text: `El asistente (Codex) llegó al límite de uso de su cuenta.${cuando ? ` Vuelve a funcionar: ${cuando}.` : ''}`, acciones: [] };
    }
    throw Object.assign(new Error(`Codex no pudo contestar: ${msg.slice(0, 300)}`), { status: 500 });
  } finally {
    sesiones.delete(clave);
    liberar();
  }
}

module.exports = { ask, enabled, herramienta, motor: 'codex' };
