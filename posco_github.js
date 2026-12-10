// ============================================================================
// Actualizar Data through GitHub Actions (when this PC's internet is too slow for POSCO)
//   GitHub (.github/workflows/posco-data-excel.yml) opens POSCO, downloads the report and leaves it
//   ENCRYPTED (POSCO_FILE_KEY) as an artifact of the run: the repo is public, so nothing readable is left there.
//   The server here starts that run, waits for it, downloads the artifact, decrypts it and pastes it
//   into PegarData as always (runActualizarData with download = fetchReportFromGitHub).
//   Turned on only when .env has POSCO_GITHUB_TOKEN and POSCO_FILE_KEY; without them it runs on this PC.
// ============================================================================

const crypto = require('crypto');
const fs = require('fs');
const os = require('os');
const path = require('path');
const zlib = require('zlib');

const WORKFLOW_FILE = 'posco-data-excel.yml';
const ARTIFACT_NAME = 'posco-data';

function keyOf(secret) {
  const value = String(secret || '').trim();
  if (!value) throw new Error('Falta POSCO_FILE_KEY.');
  return crypto.createHash('sha256').update(value).digest();
}

function encryptFile(buffer, secret, meta) {
  const iv = crypto.randomBytes(12);
  const cipher = crypto.createCipheriv('aes-256-gcm', keyOf(secret), iv);
  const data = Buffer.concat([cipher.update(buffer), cipher.final()]);
  return JSON.stringify({ v: 1, ...meta, iv: iv.toString('base64'), tag: cipher.getAuthTag().toString('base64'), data: data.toString('base64') });
}

function decryptFile(text, secret) {
  const box = JSON.parse(text);
  const decipher = crypto.createDecipheriv('aes-256-gcm', keyOf(secret), Buffer.from(box.iv, 'base64'));
  decipher.setAuthTag(Buffer.from(box.tag, 'base64'));
  let buffer;
  try {
    buffer = Buffer.concat([decipher.update(Buffer.from(box.data, 'base64')), decipher.final()]);
  } catch {
    throw new Error('No se pudo descifrar el Excel de GitHub: POSCO_FILE_KEY no es la misma en GitHub y en esta PC.');
  }
  return { buffer, meta: box };
}

// the artifact comes as a .zip with one file: read it with zlib (no zip library in the project)
function firstFileOfZip(zip) {
  let eocd = -1;
  for (let i = zip.length - 22; i >= Math.max(0, zip.length - 65557); i--) {
    if (zip.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('El archivo de GitHub no es un zip válido.');
  const central = zip.readUInt32LE(eocd + 16);
  if (zip.readUInt32LE(central) !== 0x02014b50) throw new Error('El zip de GitHub está dañado.');
  const method = zip.readUInt16LE(central + 10);
  const compressedSize = zip.readUInt32LE(central + 20);
  const local = zip.readUInt32LE(central + 42);
  const start = local + 30 + zip.readUInt16LE(local + 26) + zip.readUInt16LE(local + 28);
  const body = zip.subarray(start, start + compressedSize);
  if (method === 0) return body;
  if (method === 8) return zlib.inflateRawSync(body);
  throw new Error(`El zip de GitHub usa una compresión desconocida (${method}).`);
}

const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));

function githubApi(token, repo) {
  return async (url, options = {}) => {
    const response = await fetch(url.startsWith('http') ? url : `https://api.github.com/repos/${repo}${url}`, {
      ...options,
      headers: {
        Accept: 'application/vnd.github+json',
        Authorization: `Bearer ${token}`,
        'X-GitHub-Api-Version': '2022-11-28',
        'User-Agent': 'reunion-123',
        ...(options.headers || {})
      }
    });
    if (!response.ok) {
      const hint = response.status === 401 || response.status === 403 || response.status === 404
        ? ' Revisa que POSCO_GITHUB_TOKEN siga vigente y tenga permiso Actions (lectura y escritura) en el repo.' : '';
      throw new Error(`GitHub respondió HTTP ${response.status}.${hint}`);
    }
    return response;
  };
}

// starts the run, waits for it and gives the report like downloadPoscoReport does: { path, temporaryDirectory, start, end }
async function fetchReportFromGitHub({ token, repo, secret, branch = 'main', log = console.log, maxWaitMs = 25 * 60 * 1000 } = {}) {
  keyOf(secret); // fail before starting the run if the key is missing
  const api = githubApi(token, repo);
  const requestId = `${Date.now()}-${crypto.randomBytes(4).toString('hex')}`;
  const since = Date.now() - 60 * 1000;
  await api(`/actions/workflows/${WORKFLOW_FILE}/dispatches`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ ref: branch, inputs: { request_id: requestId } })
  });
  log(` Actualizar Data: GitHub Actions iniciado (${requestId}), esperando el Excel de POSCO...`);

  const deadline = Date.now() + maxWaitMs;
  let run = null;
  while (Date.now() < deadline) {
    await sleep(run ? 15000 : 5000);
    if (!run) {
      const list = await (await api(`/actions/workflows/${WORKFLOW_FILE}/runs?event=workflow_dispatch&per_page=20`)).json();
      run = (list.workflow_runs || []).find(r => String(r.display_title || '').includes(requestId) && Date.parse(r.created_at) >= since) || null;
      continue;
    }
    run = await (await api(`/actions/runs/${run.id}`)).json();
    if (run.status === 'completed') break;
  }
  if (!run) throw new Error('GitHub no arrancó el proceso de Actualizar Data.');
  if (run.status !== 'completed') throw new Error(`GitHub tardó más de ${Math.round(maxWaitMs / 60000)} minutos. Revisa: ${run.html_url}`);
  if (run.conclusion !== 'success') throw new Error(`GitHub no pudo bajar el Excel de POSCO (${run.conclusion}). Detalle: ${run.html_url}`);

  const artifacts = await (await api(`/actions/runs/${run.id}/artifacts`)).json();
  const artifact = (artifacts.artifacts || []).find(a => a.name === ARTIFACT_NAME);
  if (!artifact) throw new Error(`GitHub terminó pero no dejó el Excel. Detalle: ${run.html_url}`);
  const zip = Buffer.from(await (await api(artifact.archive_download_url)).arrayBuffer());
  const { buffer, meta } = decryptFile(firstFileOfZip(zip).toString('utf8'), secret);

  const temporaryDirectory = fs.mkdtempSync(path.join(os.tmpdir(), 'reunion123-posco-gh-'));
  const destination = path.join(temporaryDirectory, path.basename(meta.name || 'posco-reporte.xlsx'));
  fs.writeFileSync(destination, buffer);
  log(` Reporte POSCO recibido de GitHub (${Math.round(buffer.length / 1024)} KB).`);
  return { path: destination, temporaryDirectory, start: new Date(meta.start), end: new Date(meta.end) };
}

module.exports = { fetchReportFromGitHub, encryptFile, decryptFile, firstFileOfZip };

// In GitHub Actions: node posco_github.js download <folder>  -> <folder>/posco.enc
if (require.main === module) {
  (async () => {
    const [command, folder] = process.argv.slice(2);
    if (command !== 'download' || !folder) throw new Error('Uso: node posco_github.js download <carpeta>');
    keyOf(process.env.POSCO_FILE_KEY);
    const { downloadPoscoReport } = require('./actualizar_data');
    const report = await downloadPoscoReport();
    try {
      fs.mkdirSync(folder, { recursive: true });
      const box = encryptFile(fs.readFileSync(report.path), process.env.POSCO_FILE_KEY, {
        name: path.basename(report.path), start: report.start.toISOString(), end: report.end.toISOString()
      });
      fs.writeFileSync(path.join(folder, 'posco.enc'), box);
      console.log('Excel de POSCO cifrado y listo.');
    } finally {
      fs.rmSync(report.temporaryDirectory, { recursive: true, force: true });
    }
  })().catch(error => { console.error(error.message); process.exit(1); });
}
