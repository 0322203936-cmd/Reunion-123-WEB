// ============================================================================
// PRESUPUESTO (budget) from their SharePoint Excel, sheet "PPTO", ONLY READ (nothing is ever written there)
//   Read with Microsoft Graph (MS_TENANT_ID / MS_CLIENT_ID / MS_CLIENT_SECRET + PPTO_LINK, the sharing link,
//   in .env). Row 2 has the week numbers, row 1 the "Nst Quarter YYYY" labels that give each column's year;
//   the flowers go from row 3 until "Total PPTO". Values are thousands of stems (x 1000 here).
//   The last copy read is kept in data/presupuesto_ppto.json, so it still works without internet or after a
//   restart; the file is downloaded again only when SharePoint says it changed.
//   appendBuilder.presupuestoRows turns it into PRESUPUESTO rows where a flower has no CORTE that week.
// ============================================================================

const fs = require('fs');
const path = require('path');

const CACHE_FILE = path.join(__dirname, 'data', 'presupuesto_ppto.json');
const SHEET = 'PPTO';

function settings(env = process.env) {
  const s = {
    tenant: String(env.MS_TENANT_ID || '').trim(),
    client: String(env.MS_CLIENT_ID || '').trim(),
    secret: String(env.MS_CLIENT_SECRET || '').trim(),
    link: String(env.PPTO_LINK || '').trim()
  };
  return s.tenant && s.client && s.secret && s.link ? s : null;
}

function readCache() {
  try { return JSON.parse(fs.readFileSync(CACHE_FILE, 'utf8')); } catch { return null; }
}

// values (rows of the used range, from A1) -> { flores: [{ name, weeks: { 'YYYY-W': stems } }] }
function parsePpto(values) {
  const yearRow = values[0] || [];
  const weekRow = values[1] || [];
  const yearOf = [];
  let year = null;
  for (let c = 0; c < weekRow.length; c++) {
    const m = /quarter\s+(\d{4})/i.exec(String(yearRow[c] || ''));
    if (m) year = Number(m[1]);
    yearOf[c] = year;
  }
  const flores = [];
  for (let r = 2; r < values.length; r++) {
    const name = String(values[r][0] || '').replace(/\s+/g, ' ').trim();
    if (!name) continue;
    if (/^total/i.test(name)) break; // the next tables (Densidad, Metros...) are not budget
    const weeks = {};
    for (let c = 2; c < weekRow.length; c++) {
      const w = weekRow[c];
      const q = values[r][c];
      if (!Number.isInteger(w) || w < 1 || w > 53 || !yearOf[c] || typeof q !== 'number' || !(q > 0)) continue;
      const key = `${yearOf[c]}-${w}`;
      weeks[key] = (weeks[key] || 0) + Math.round(q * 1000);
    }
    flores.push({ name, weeks });
  }
  return { flores };
}

async function graph(s) {
  const tr = await fetch(`https://login.microsoftonline.com/${encodeURIComponent(s.tenant)}/oauth2/v2.0/token`, {
    method: 'POST',
    body: new URLSearchParams({ client_id: s.client, client_secret: s.secret, scope: 'https://graph.microsoft.com/.default', grant_type: 'client_credentials' })
  });
  const tj = await tr.json().catch(() => ({}));
  if (!tj.access_token) throw new Error(`Microsoft no dio acceso (${String(tj.error || tr.status)}).`);
  return async url => {
    const r = await fetch(`https://graph.microsoft.com/v1.0${url}`, { headers: { Authorization: `Bearer ${tj.access_token}` } });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(`SharePoint respondió ${r.status} (${j.error && j.error.code || 'error'}).`);
    return j;
  };
}

// asks SharePoint if the file changed; downloads and parses PPTO only then. Returns { changed, data }
async function refreshPpto(env = process.env) {
  const s = settings(env);
  const cached = readCache();
  if (!s) return { changed: false, data: cached };
  const g = await graph(s);
  const share = 'u!' + Buffer.from(s.link).toString('base64').replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
  const item = await g(`/shares/${share}/driveItem?$select=id,name,lastModifiedDateTime,parentReference`);
  if (cached && cached.modified === item.lastModifiedDateTime && Array.isArray(cached.flores)) return { changed: false, data: cached };
  const range = await g(`/drives/${item.parentReference.driveId}/items/${item.id}/workbook/worksheets('${SHEET}')/usedRange(valuesOnly=true)?$select=address,values`);
  if (!/^'?PPTO'?!A1:/i.test(String(range.address || ''))) throw new Error(`La hoja ${SHEET} ya no empieza en A1 (${range.address}).`);
  const data = { file: item.name, modified: item.lastModifiedDateTime, readAt: new Date().toISOString(), ...parsePpto(range.values || []) };
  fs.mkdirSync(path.dirname(CACHE_FILE), { recursive: true });
  fs.writeFileSync(CACHE_FILE, JSON.stringify(data));
  return { changed: true, data };
}

module.exports = { refreshPpto, readCache, parsePpto, settings };
