'use strict';
// Servidor MCP (stdio) que agente_codex.js le da a Codex: le presenta las herramientas del asistente
// (las mismas de agente.js) y cada llamada se la pide al servidor de Reunion por
// POST /api/agente/herramienta con la clave de esa pregunta. Codex lo arranca y lo cierra solo.
const readline = require('readline');
const { TOOLS } = require('./agente');

const URL_BASE = process.env.REUNION_AGENTE_URL || 'http://127.0.0.1:3070';
const CLAVE = process.env.REUNION_AGENTE_CLAVE || '';
console.log = (...a) => process.stderr.write(a.join(' ') + '\n'); // stdout es solo para JSON-RPC

const send = msg => process.stdout.write(JSON.stringify(msg) + '\n');

async function llamar(name, args) {
  const r = await fetch(`${URL_BASE}/api/agente/herramienta`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ clave: CLAVE, name, args: args || {} })
  });
  const body = await r.json().catch(() => ({}));
  if (!r.ok) return { text: body.error || `Error ${r.status}`, isError: true };
  return { text: String(body.text || ''), isError: !!body.isError };
}

readline.createInterface({ input: process.stdin }).on('line', async line => {
  let m;
  try { m = JSON.parse(line); } catch (e) { return; }
  if (m.id === undefined) return; // notificaciones
  try {
    if (m.method === 'initialize') {
      send({ jsonrpc: '2.0', id: m.id, result: { protocolVersion: (m.params && m.params.protocolVersion) || '2025-06-18', capabilities: { tools: {} }, serverInfo: { name: 'reunion', version: '1.0' } } });
    } else if (m.method === 'tools/list') {
      send({ jsonrpc: '2.0', id: m.id, result: { tools: TOOLS.map(t => ({ name: t.name, description: t.description, inputSchema: t.input_schema })) } });
    } else if (m.method === 'tools/call') {
      const { text, isError } = await llamar(m.params.name, m.params.arguments);
      send({ jsonrpc: '2.0', id: m.id, result: { content: [{ type: 'text', text }], isError } });
    } else if (m.method === 'ping') {
      send({ jsonrpc: '2.0', id: m.id, result: {} });
    } else {
      send({ jsonrpc: '2.0', id: m.id, error: { code: -32601, message: 'Method not found' } });
    }
  } catch (e) {
    send({ jsonrpc: '2.0', id: m.id, error: { code: -32603, message: String((e && e.message) || e) } });
  }
});
