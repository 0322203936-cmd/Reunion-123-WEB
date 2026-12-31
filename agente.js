'use strict';
// Asistente (icono de chat): contesta preguntas sobre Reunion 123 y Requerimiento Vs Proyeccion.
// SOLO LECTURA: sus herramientas leen los libros que el servidor tiene en memoria; ninguna escribe.
// Modelos: Haiku contesta todo (USA_SONNET = false). Con USA_SONNET = true, si la pregunta es complicada
// (él mismo lo decide con la herramienta pasar_a_experto, se atora o rechaza) empieza de nuevo con Sonnet.
// Necesita ANTHROPIC_API_KEY en .env.

const Anthropic = require('@anthropic-ai/sdk');
const fs = require('fs');
const path = require('path');
const SimOps = require('./simOps');
const DashOps = require('./dashOps');
const PlanFaltantes = require('./planFaltantes');
const Calculo = require('./calculo');

const HAIKU = 'claude-haiku-5-5';
const SONNET = 'claude-sonnet-5-5';
const USA_SONNET = false; // true = Haiku puede pasar las preguntas difíciles a Sonnet (más caro)
const HAIKU_MAX_ROUNDS = USA_SONNET ? 6 : 16;
const SONNET_MAX_ROUNDS = 16;
const RESULT_MAX_CHARS = 40000;
const BOOKS = { reunion: 'Reunion 123', rvp: 'Requerimiento Vs Proyeccion' };

// ---------- gasto: tope por pregunta (diario opcional), registro en data/agente_gasto.json ----------
const DAILY_LIMIT_USD = null; // sin tope diario; un numero (ej. 1.00) lo vuelve a poner
const QUESTION_LIMIT_USD = 0.25;
const LEDGER_FILE = path.join(__dirname, 'data', 'agente_gasto.json');
// dólares por millón de tokens: entrada, salida, escribir caché (5 min = 1.25x), leer caché
const PRICES = {
  [HAIKU]: { in: 0.10, out: 0.50, write: 0.125, read: 0.01, bigIn: 0.50, bigOut: 2.50 }, // bigIn/bigOut: prompt > 100K
  [SONNET]: { in: 2, out: 10, write: 2.5, read: 0.10 }
};
function costOf(model, u) {
  const p = PRICES[model] || PRICES[SONNET];
  const inTok = (u.input_tokens || 0), write = (u.cache_creation_input_tokens || 0), read = (u.cache_read_input_tokens || 0), out = (u.output_tokens || 0);
  const big = p.bigIn && inTok + write + read > 100000;
  const k = big ? p.bigIn / p.in : 1;
  return ((inTok * (big ? p.bigIn : p.in)) + write * p.write * k + read * p.read * k + out * (big ? p.bigOut : p.out)) / 1e6;
}
const todayKey = () => new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Tijuana' }).format(new Date());
function readLedger() {
  try { const l = JSON.parse(fs.readFileSync(LEDGER_FILE, 'utf8')); return { dias: l.dias || {}, preguntas: l.preguntas || [] }; } catch (e) { return { dias: {}, preguntas: [] }; }
}
function writeLedger(l) {
  try { l.preguntas = l.preguntas.slice(-500); fs.writeFileSync(LEDGER_FILE, JSON.stringify(l, null, 1)); } catch (e) { console.error(' Asistente: no se pudo guardar el gasto:', e.message); }
}
function spentToday() { const d = readLedger().dias[todayKey()]; return d ? d.usd : 0; }
function gasto() {
  const l = readLedger();
  const dias = Object.entries(l.dias).sort((a, b) => b[0].localeCompare(a[0]));
  const total = dias.reduce((t, [, d]) => t + d.usd, 0);
  return { hoy: l.dias[todayKey()] || { usd: 0, preguntas: 0 }, tope_diario_usd: DAILY_LIMIT_USD, total_usd: Math.round(total * 10000) / 10000, ultimos_dias: dias.slice(0, 14).map(([dia, d]) => ({ dia, usd: Math.round(d.usd * 10000) / 10000, preguntas: d.preguntas })) };
}

// ---------- celdas ----------
function colToNum(col) { let n = 0; for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
function numToCol(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
const EPOCH = Date.UTC(1899, 11, 30);
function serialToIso(n) { return new Date(EPOCH + Math.round(n) * 86400000).toISOString().slice(0, 10); }
const norm = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toUpperCase();

function isDateFormat(nf) { return typeof nf === 'string' && /[dy]/i.test(nf) && !/0\.0|#/.test(nf); }
// valor que ve el usuario: fechas como AAAA-MM-DD, el resto tal cual
function shown(cell, header) {
  if (!cell || cell.v == null || cell.v === '') return null;
  const v = cell.v;
  if (typeof v === 'number' && v > 30000 && v < 80000 && ((cell.s && isDateFormat(cell.s.nf)) || /fecha|date/i.test(header || ''))) return serialToIso(v);
  if (typeof v === 'string') return v.replace(/\s+$/, '');
  return v;
}

function sheetOf(book, name) {
  if (!book || !book.sheets) return null;
  if (book.sheets[name]) return book.sheets[name];
  const k = Object.keys(book.sheets).find(n => norm(n) === norm(name));
  return k ? book.sheets[k] : null;
}
function lastRow(sheet) {
  let max = 0;
  for (const k of Object.keys(sheet.cells || {})) { const m = /\d+$/.exec(k); if (m) { const r = +m[0]; if (r > max && sheet.cells[k] && sheet.cells[k].v != null && sheet.cells[k].v !== '') max = r; } }
  return max;
}
function lastCol(sheet) {
  let max = 0;
  for (const k of Object.keys(sheet.cells || {})) { const m = /^[A-Z]+/.exec(k); if (m) max = Math.max(max, colToNum(m[0])); }
  return max;
}
// fila de encabezados: entre las filas 1-6, la que tiene más textos
function headerRow(sheet, given) {
  if (given) return given;
  let best = 1, bestCount = -1;
  const cols = Math.min(lastCol(sheet), 200);
  for (let r = 1; r <= 6; r++) {
    let count = 0;
    for (let c = 1; c <= cols; c++) { const cell = sheet.cells[numToCol(c) + r]; if (cell && typeof cell.v === 'string' && cell.v.trim()) count++; }
    if (count > bestCount) { best = r; bestCount = count; }
  }
  return best;
}
function headersOf(sheet, hr) {
  const out = {};
  const cols = Math.min(lastCol(sheet), 300);
  for (let c = 1; c <= cols; c++) { const col = numToCol(c); const cell = sheet.cells[col + hr]; if (cell && cell.v != null && String(cell.v).trim()) out[col] = String(cell.v).trim(); }
  return out;
}
// columna por letra ("N") o por nombre del encabezado ("Total Tallos 1")
function resolveCol(ref, headers) {
  const s = String(ref || '').trim();
  if (/^[A-Z]{1,3}$/.test(s)) return s;
  const hits = Object.entries(headers).filter(([, h]) => norm(h) === norm(s));
  if (hits.length === 1) return hits[0][0];
  if (hits.length > 1) throw new Error(`La columna "${s}" se repite (${hits.map(h => h[0]).join(', ')}): usa la letra.`);
  throw new Error(`No existe la columna "${s}". Encabezados: ${Object.entries(headers).slice(0, 80).map(([c, h]) => `${c}=${h}`).join(', ')}`);
}
function matches(val, f) {
  const op = f.op || 'igual';
  const a = val == null ? '' : val;
  const b = f.valor;
  const numA = typeof a === 'number' ? a : (a !== '' && !isNaN(+a) ? +a : null);
  const numB = b !== '' && b != null && !isNaN(+b) ? +b : null;
  switch (op) {
    case 'igual': return numA != null && numB != null ? numA === numB : norm(a) === norm(b);
    case 'distinto': return numA != null && numB != null ? numA !== numB : norm(a) !== norm(b);
    case 'contiene': return norm(a).includes(norm(b));
    case 'en': return (Array.isArray(b) ? b : [b]).some(x => norm(a) === norm(x));
    case 'mayor': return numA != null && numB != null ? numA > numB : String(a) > String(b);
    case 'menor': return numA != null && numB != null ? numA < numB : String(a) < String(b);
    case 'vacio': return a === '' || a == null;
    case 'no_vacio': return !(a === '' || a == null);
    default: throw new Error(`Operador desconocido: ${op}`);
  }
}
function clip(obj) {
  const s = JSON.stringify(obj);
  return s.length > RESULT_MAX_CHARS ? s.slice(0, RESULT_MAX_CHARS) + ' …(recortado: pide menos filas o usa filtros)' : s;
}

// ---------- herramientas ----------
const TOOLS = [
  {
    name: 'calcular',
    description: 'Corre un programa de Python que TÚ escribes sobre una copia de TODOS los datos (libros reunion, rvp y cosecha = Plan de cosecha), para analizar a fondo: cruzar hojas, comparar semanas, clientes, recetas, colores, buscar causas o probar alternativas. Úsala con libertad, las veces que haga falta. Python 3 sin pandas ni internet (sí hay sqlite3, csv, statistics, collections). Ayudas: from reunion import hojas, filas, celdas. hojas() = lista con libro, hoja, encabezados y número de filas; filas("rvp", "Append") = lista de dict por encabezado (más _fila); celdas(libro, hoja) = la hoja completa como filas y columnas, útil para "Reunion" y los P Cosecha. Las fechas vienen como texto AAAA-MM-DD y los números como número. Imprime con print() solo el resumen que necesitas (máximo 20,000 caracteres). Cada programa empieza de cero, dura máximo 120 s y no cambia nada real. Son los datos reales: no incluye las simulaciones del usuario ni sus filtros de pantalla.',
    input_schema: { type: 'object', properties: { codigo: { type: 'string', description: 'Programa completo de Python' } }, required: ['codigo'] }
  },
  {
    name: 'listar_hojas',
    description: 'Lista las hojas de un libro con su tamaño, si está oculta y sus encabezados (letra=nombre). Úsala primero para saber qué columnas hay.',
    input_schema: { type: 'object', properties: { libro: { type: 'string', enum: Object.keys(BOOKS) } }, required: ['libro'], additionalProperties: false }
  },
  {
    name: 'leer_rango',
    description: 'Lee celdas de una hoja (máx. 3000 celdas). Las fechas salen como AAAA-MM-DD. con_formulas=true agrega la fórmula de cada celda que tenga.',
    input_schema: {
      type: 'object',
      properties: {
        libro: { type: 'string', enum: Object.keys(BOOKS) },
        hoja: { type: 'string' },
        rango: { type: 'string', description: 'Ej. "A1:F40" o "B20"' },
        con_formulas: { type: 'boolean' }
      },
      required: ['libro', 'hoja', 'rango'], additionalProperties: false
    }
  },
  {
    name: 'buscar',
    description: 'Busca un texto (sin importar mayúsculas ni espacios de más) en una hoja o en una columna y regresa las filas que lo contienen con sus valores por encabezado. Máx. 40 filas.',
    input_schema: {
      type: 'object',
      properties: {
        libro: { type: 'string', enum: Object.keys(BOOKS) },
        hoja: { type: 'string' },
        texto: { type: 'string' },
        columna: { type: 'string', description: 'Letra o nombre del encabezado (opcional)' },
        columnas_a_mostrar: { type: 'array', items: { type: 'string' }, description: 'Opcional: solo estas columnas en el resultado' },
        fila_encabezado: { type: 'integer' }
      },
      required: ['libro', 'hoja', 'texto'], additionalProperties: false
    }
  },
  {
    name: 'sumar',
    description: 'Suma y cuenta filas de una hoja con filtros, opcionalmente agrupadas (como una tabla dinámica). Úsala para totales de tallos, pedidos por semana, por flor, por distribuidor, etc. Las fechas se comparan como AAAA-MM-DD.',
    input_schema: {
      type: 'object',
      properties: {
        libro: { type: 'string', enum: Object.keys(BOOKS) },
        hoja: { type: 'string' },
        valores: { type: 'array', items: { type: 'string' }, description: 'Columnas a sumar (letra o encabezado). Vacío = solo contar filas.' },
        filtros: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              columna: { type: 'string' },
              op: { type: 'string', enum: ['igual', 'distinto', 'contiene', 'en', 'mayor', 'menor', 'vacio', 'no_vacio'] },
              valor: { description: 'Texto o número; para "en" una lista' }
            },
            required: ['columna'], additionalProperties: false
          }
        },
        agrupar_por: { type: 'array', items: { type: 'string' }, description: 'Hasta 3 columnas' },
        fila_encabezado: { type: 'integer' }
      },
      required: ['libro', 'hoja'], additionalProperties: false
    }
  },
  {
    name: 'tabla_en_pantalla',
    description: 'La tabla dinámica que el usuario tiene abierta, EXACTAMENTE como la ve: con sus filtros propios, sus semanas y su Corte Diario o Semanal (y su simulación, si hay). Sin agrupar_por ni filtros regresa la tabla tal cual. Con agrupar_por y/o filtros suma solo las filas que cuentan en esa tabla (ej. agrupar_por ["Distribuidor"] y filtro "Flor General (Formula)" = MATRICARIA da el desglose: inventario, corte, compra, pedidos y dif).',
    input_schema: {
      type: 'object',
      properties: {
        filtros: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              columna: { type: 'string' },
              op: { type: 'string', enum: ['igual', 'distinto', 'contiene', 'en', 'mayor', 'menor', 'vacio', 'no_vacio'] },
              valor: { description: 'Texto o número; para "en" una lista' }
            },
            required: ['columna'], additionalProperties: false
          }
        },
        agrupar_por: { type: 'array', items: { type: 'string' }, description: 'Hasta 3 columnas' }
      },
      additionalProperties: false
    }
  },
  {
    name: 'plan_faltantes',
    description: 'Arma el PLAN para cubrir faltantes (negativos) con cantidades ya calculadas: qué sobra de la semana anterior, qué compra mover, qué bouquets cambiar de receta (cliente, ramos, flor que se quita y flor que entra), cuánto comprar y de qué colores, y qué estimados negociar. Úsala siempre que pregunten qué hacer, qué recomiendas, cómo reducir o cubrir negativos, cambiar o armar recetas. Sin flor ni semana escoge los faltantes más grandes. No necesitas saber el bouquet: ella los busca. Trabaja con toda la hoja Append sin presupuesto, no con los filtros de la tabla abierta.',
    input_schema: {
      type: 'object',
      properties: {
        flor: { type: 'string', description: 'Opcional, ej. SUNFLOWER' },
        semana: { type: 'integer', description: 'Opcional: Semana Prod' },
        cuantos: { type: 'integer', description: 'Cuántos faltantes planear (1 a 5; normal 3)' },
        para_simular: { type: 'boolean', description: 'true = cada receta trae pasos_para_simular, listos para pasarlos a la herramienta "simular"' }
      },
      additionalProperties: false
    }
  },
  {
    name: 'tablas_dinamicas',
    description: 'Muestra cómo están armadas las tablas dinámicas de un libro (hoja origen, filas, columnas, valores y filtros guardados en el libro). Cada PC puede tener otros filtros: para la tabla que el usuario tiene abierta usa "tabla_en_pantalla". Para otra tabla, repite el cálculo con "sumar" sobre la hoja origen, desde la semana actual si tiene weekFrom, y di qué filtros usaste.',
    input_schema: { type: 'object', properties: { libro: { type: 'string', enum: Object.keys(BOOKS) } }, required: ['libro'], additionalProperties: false }
  },
  {
    name: 'simular',
    description: 'Crea una SIMULACIÓN en la pantalla del usuario (solo en su PC, nunca se guarda; se quita con Restaurar o recargando). Úsala cuando pidan simular, "qué pasa si", agregar un pedido/estimado o producción para ver si queda en rojo. Tipos de paso: "pedido" = pedido nuevo de cliente (Requerimiento): agrega una fila a PegarData con flor, color (opcional), fecha (o semana) de producción y tallos; sube el Req de Reunion y entra al Append/tablas dinámicas. "bouquet" = pedido de un BOUQUET o producto armado por CAJAS (ej. "150 cajas de BQ WILD MIX GF"): da la descripcion (columna Descripcion de PegarData, ej. BQ WILD MIX GF), las cajas y la fecha o semana; copia las flores de un pedido real con esa descripción (mismos tallos por caja) — úsalo siempre que hablen de cajas de un bouquet, nunca lo partas tú en pedidos sueltos. En pedido y bouquet puedes dar "cliente" (Distribuidor o Cust Name de PegarData, ej. GALLERIA) para que la orden quede dentro de ese cliente, y "orden" (No. del pedido; si no, se pone SIM-xxx). "modificar_pedidos" = cambia pedidos que YA existen en PegarData: "filtro" (cliente, orden, flor, color, descripcion, fecha o semana; combina los que digan) y "accion": "quitar" (como si no existieran), "multiplicar" con "factor" (1.2 = +20%, 0.5 = la mitad) o "mover" con "nueva_fecha" o "nueva_semana". "produccion" = corte / producción extra de una flor (y color) en una fecha o semana, en tallos: entra como Proyeccion (CORTE) en el Append / tablas dinámicas y suma al Cor de Reunion si esa fecha está. "reunion" = cambia una celda de la hoja Reunion de una flor: columna Inv (sin fecha = inventario B), Min, o Cor/Bot/Req/Fal/Inv de una fecha; usa "sumar" para agregar o "valor" para poner. Producción/corte extra = tipo "produccion" (para tocar solo la celda Cor de Reunion: reunion columna Cor con sumar). "celdas" = celdas exactas (libro, hoja, {coord: valor}). Si no está claro si es pedido o producción, o la fecha/semana, PREGUNTA antes. Las fechas van en AAAA-MM-DD; si dan solo la semana usa "semana" (número; semanas de sábado a viernes) y se toma la fecha de producción que usan los pedidos reales de esa semana (o el lunes).',
    input_schema: {
      type: 'object',
      properties: {
        descripcion: { type: 'string', description: 'Texto corto para el letrero, ej. "MATRICARIA 2027-01-09 pedido +1,000"' },
        pasos: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              tipo: { type: 'string', enum: ['pedido', 'bouquet', 'modificar_pedidos', 'produccion', 'reunion', 'celdas'] },
              cliente: { type: 'string', description: 'pedido/bouquet: cliente (Distribuidor o Cust Name)' },
              orden: { type: 'string', description: 'pedido/bouquet/produccion: No. de la orden simulada' },
              filtro: { type: 'object', description: 'modificar_pedidos: { cliente, orden, flor, color, descripcion, fecha, semana }' },
              accion: { type: 'string', enum: ['quitar', 'multiplicar', 'mover'], description: 'modificar_pedidos' },
              factor: { type: 'number', description: 'modificar_pedidos multiplicar' },
              nueva_fecha: { type: 'string', description: 'modificar_pedidos mover: AAAA-MM-DD' },
              nueva_semana: { type: 'number', description: 'modificar_pedidos mover' },
              descripcion: { type: 'string', description: 'bouquet: Descripcion de PegarData, ej. BQ WILD MIX GF' },
              cajas: { type: 'number', description: 'bouquet: número de cajas' },
              semana: { type: 'number', description: 'semana de producción (en vez de fecha)' },
              flor: { type: 'string' },
              color: { type: 'string' },
              fecha: { type: 'string', description: 'AAAA-MM-DD' },
              tallos: { type: 'number' },
              estimado: { type: 'boolean', description: 'pedido estimado (no firme)' },
              columna: { type: 'string', description: 'Inv, Min, Cor, Bot, Req o Fal' },
              sumar: { type: 'number' },
              valor: {},
              libro: { type: 'string', enum: Object.keys(BOOKS) },
              hoja: { type: 'string' },
              celdas: { type: 'object' }
            },
            required: ['tipo'],
            additionalProperties: false
          }
        }
      },
      required: ['descripcion', 'pasos'],
      additionalProperties: false
    }
  },
  {
    name: 'crear_dashboard',
    description: 'Crea (o cambia) un DASHBOARD que se abre en una ventana encima de la hoja del usuario y se guarda en su PC para volver a abrirlo sin costo; se recalcula solo con los datos de cada momento. Es una receta: cada widget dice qué hoja, filtros, agrupación y valores calcular. Tipos: numero (cifras grandes), tabla, barras, lineas, texto. Revisa antes los encabezados con listar_hojas. Para cambiar el dashboard que el usuario tiene abierto usa reemplazar_abierto=true y manda la receta completa (la que te llega en el contexto, con tus cambios). Máximo 12 widgets.',
    input_schema: {
      type: 'object',
      properties: {
        titulo: { type: 'string' },
        reemplazar_abierto: { type: 'boolean' },
        widgets: { type: 'array', items: {
            type: 'object',
            properties: {
              tipo: { type: 'string', enum: ['numero', 'tabla', 'barras', 'lineas', 'texto'] },
              titulo: { type: 'string' },
              libro: { type: 'string', enum: Object.keys(BOOKS) },
              hoja: { type: 'string' },
              filtros: { type: 'array', items: { type: 'object', properties: { columna: { type: 'string' }, op: { type: 'string', enum: ['igual', 'distinto', 'contiene', 'en', 'mayor', 'menor', 'vacio', 'no_vacio'] }, valor: {} }, required: ['columna'], additionalProperties: false } },
              agrupar_por: { type: 'array', items: { type: 'string' }, description: 'Eje horizontal (gráficas) o filas (tabla); hasta 3 columnas' },
              series_por: { type: 'string', description: 'Solo barras/lineas: una serie por cada valor de esta columna (máx. 8, el resto en "Otros"); usa un solo valor' },
              valores: { type: 'array', items: { type: 'object', properties: { columna: { type: 'string', description: 'Columna numérica, o "dif" en el Append (= Total Tallos 1 - Total de tallos 2, lo que usan sus tablas dinámicas). Sin columna = contar filas' }, calculo: { type: 'string', enum: ['suma', 'conteo', 'promedio', 'min', 'max'] }, nombre: { type: 'string' } }, additionalProperties: false } },
              orden: { type: 'string', enum: ['etiqueta', 'valor_desc', 'valor_asc'] },
              limite: { type: 'number' },
              ancho: { type: 'number', enum: [1, 2], description: '2 = todo el ancho' },
              texto: { type: 'string', description: 'Solo tipo texto' },
              fila_encabezado: { type: 'number' }
            },
            required: ['tipo'],
            additionalProperties: false
          } }
      },
      required: ['titulo', 'widgets'],
      additionalProperties: false
    }
  },
  {
    name: 'quitar_simulacion',
    description: 'Quita la simulación de la pantalla del usuario (como el botón Restaurar): vuelve a los datos reales.',
    input_schema: { type: 'object', properties: {}, additionalProperties: false }
  },
  {
    name: 'estado_actualizaciones',
    description: 'Última vez que corrieron Actualizar Data, Actualizar Inventario e Inventario Viernes (y si fallaron), fecha del inventario y del presupuesto, y cuánto ha gastado este asistente (hoy, por día y total, en dólares).',
    input_schema: { type: 'object', properties: {}, additionalProperties: false }
  }
];
const ESCALATE_TOOL = {
  name: 'pasar_a_experto',
  description: 'Pasa la pregunta a un modelo más capaz. Úsala ANTES de investigar si la pregunta pide explicar por qué algo no cuadra, comparar varias hojas, analizar tendencias, armar algo nuevo, o si no estás seguro de poder contestarla bien.',
  input_schema: { type: 'object', properties: { motivo: { type: 'string' } }, required: ['motivo'], additionalProperties: false }
};

// ---------- la tabla dinámica abierta, como la ve el usuario (la manda la página: pivot.js forAssistant) ----------
function tablaDe(ctx) {
  const t = ctx.view && ctx.view.tabla;
  const r = t && t.registros;
  const listas = r && [r.campos, r.medidas, r.valores, r.filas].every(Array.isArray) && r.valores.length === r.campos.length;
  return listas && typeof t.tabla === 'string' ? t : null;
}
// campos de la tabla en orden: el primero es lo que se ve cerrado y los demás salen al expandir
const niveles = a => (Array.isArray(a) && a.length ? a.slice(0, 12).map(x => String(x).slice(0, 80)) : undefined);
// tabla con pedidos pero sin nada de inventario, corte ni compra: el dif es solo lo pedido
function soloPedidos(t) {
  const { campos, medidas, filas } = t.registros;
  const hay = m => { const i = medidas.indexOf(m); return i < 0 ? null : filas.some(r => Number(r[campos.length + i])); };
  return hay('Total Tallos 1') === false && hay('Total de tallos 2') === true;
}
function vistaDe(t) {
  return {
    hoja: String(t.hoja || ''), corte: t.corte === 'diario' ? 'diario (la semana actual cuenta desde hoy)' : 'semanal',
    desde_semana: t.desde_semana == null ? undefined : t.desde_semana,
    filas_al_expandir: niveles(t.filas), columnas_al_expandir: niveles(t.columnas),
    filtros: Array.isArray(t.filtros) && t.filtros.length ? t.filtros : 'ninguno',
    // filtrada por pedido o cliente (pivot.js flowerTotalView): el renglón de la flor no es la suma de su detalle
    aviso: t.flor_real === true ? 'Está filtrada por pedido, cliente o descripción. El renglón de cada FLOR (primer nivel) y el Total general traen el dif REAL de esa flor en esas semanas, con TODOS los pedidos y la flor que deja el filtro Distribuidor: positivo sobra, negativo falta de verdad. Lo de adentro (al expandir) es solo lo que consume lo filtrado, y ya está descontado en el renglón de la flor: no lo restes otra vez ni digas que no cuadra. Para el dif real lee la tabla (tabla_en_pantalla sin filtros ni agrupar_por); con filtros o agrupar_por solo suma lo filtrado, o sea el consumo.'
      : soloPedidos(t) ? 'Con estos filtros la tabla solo trae PEDIDOS (sin inventario, corte ni compra): sus negativos son pedidos, NO faltantes. Para saber qué falta usa plan_faltantes o sumar sobre Append.' : undefined
  };
}
function tablaTexto(ctx) {
  const t = tablaDe(ctx);
  return t ? ` Esa hoja es una tabla dinámica y la ve así: ${JSON.stringify(vistaDe(t)).slice(0, 5000)}. Sus números salen con la herramienta tabla_en_pantalla.` : '';
}
function tablaEnPantalla(input, ctx) {
  const t = tablaDe(ctx);
  if (!t) throw new Error('El usuario no tiene abierta una tabla dinámica: usa las otras herramientas.');
  const filtros = input.filtros || [], agrupar = (input.agrupar_por || []).slice(0, 3);
  if (!filtros.length && !agrupar.length) return { vista: vistaDe(t), valores: t.valores, tabla: t.tabla.slice(0, 18000), nota: t.tabla.length > 18000 ? 'Tabla recortada: usa filtros o agrupar_por' : undefined };
  const { campos, medidas, valores, filas } = t.registros;
  const at = ref => {
    const i = campos.findIndex(c => norm(c) === norm(ref));
    if (i < 0) throw new Error(`No existe la columna "${ref}" en la tabla. Columnas: ${campos.join(', ')}`);
    return i;
  };
  const val = (row, i) => { const v = (valores[i] || [])[row[i]]; return typeof v === 'number' && v > 30000 && v < 80000 && /fecha|date/i.test(campos[i]) ? serialToIso(v) : v; };
  const fs2 = filtros.map(f => ({ ...f, i: at(f.columna) }));
  const gs = agrupar.map(at);
  const groups = new Map();
  const total = medidas.map(() => 0);
  for (const row of filas) {
    if (!fs2.every(f => matches(val(row, f.i), f))) continue;
    const key = gs.map(i => { const v = val(row, i); return v == null ? '(vacío)' : String(v).trim(); }).join(' | ');
    if (!groups.has(key)) groups.set(key, medidas.map(() => 0));
    const g = groups.get(key);
    medidas.forEach((m, k) => { const n = Number(row[campos.length + k]) || 0; g[k] += n; total[k] += n; });
  }
  const sumas = a => Object.fromEntries(medidas.map((m, k) => [m, Math.round(a[k] * 100) / 100]));
  const resultado = [...groups.entries()].sort((a, b) => a[0].localeCompare(b[0], 'es', { numeric: true }));
  return {
    vista: vistaDe(t), grupos: groups.size, total: sumas(total),
    resultado: agrupar.length ? resultado.slice(0, 300).map(([k, g]) => ({ [agrupar.join(' | ')]: k, ...sumas(g) })) : undefined,
    nota: groups.size > 300 ? 'Solo 300 grupos: agrega filtros' : groups.size ? undefined : 'Ninguna fila de la tabla cumple esos filtros'
  };
}

// sábado con que empieza la semana de producción actual (AAAA-MM-DD, hora de Tijuana)
function inicioSemana(hoy = new Date()) {
  const d = new Date(`${new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Tijuana' }).format(hoy)}T12:00:00Z`);
  d.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 1) % 7));
  return d.toISOString().slice(0, 10);
}

async function runTool(name, input, ctx) {
  if (name === 'tabla_en_pantalla') return tablaEnPantalla(input, ctx);
  if (name === 'estado_actualizaciones') return { ...(await ctx.status()), gasto_asistente: gasto() };
  if (name === 'quitar_simulacion') { (ctx.acciones || []).push({ tipo: 'restaurar' }); return { ok: true, nota: 'La página volverá a los datos reales.' }; }
  if (name === 'simular') return simular(input, ctx);
  if (name === 'crear_dashboard') return crearDashboard(input, ctx);
  if (name === 'calcular') return Calculo.correr(input.codigo, ctx, { headerRow, headersOf, shown, colToNum });
  if (name === 'plan_faltantes') {
    const append = sheetOf(await ctx.loadBook('rvp'), 'Append');
    if (!append) throw new Error('No está la hoja Append');
    const hoy = SimOps.toSerial(todayKey());
    return PlanFaltantes.planear(append, { ...input, hoy, semanaActual: SimOps.planWeek(hoy) });
  }
  const libro = input.libro;
  if (!BOOKS[libro]) throw new Error('Libro desconocido');
  const book = await ctx.loadBook(libro);
  if (name === 'listar_hojas') {
    return (book.sheetOrder || Object.keys(book.sheets)).filter(n => book.sheets[n]).map(n => {
      const sh = book.sheets[n];
      const hr = headerRow(sh);
      return { hoja: n, oculta: !!sh.hidden, ultima_fila: lastRow(sh), fila_encabezado: hr, encabezados: headersOf(sh, hr) };
    });
  }
  if (name === 'tablas_dinamicas') {
    const p = book.pivots || {};
    return Array.isArray(p) ? p : Object.entries(p).map(([id, def]) => ({ id, ...def }));
  }
  const sheet = sheetOf(book, input.hoja);
  if (!sheet) throw new Error(`No existe la hoja "${input.hoja}" en ${BOOKS[libro]}`);
  const c = sheet.cells || {};
  if (name === 'leer_rango') {
    const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(String(input.rango).toUpperCase().replace(/\$/g, '').trim());
    if (!m) throw new Error('Rango inválido');
    const c1 = colToNum(m[1]), r1 = +m[2], c2 = colToNum(m[3] || m[1]), r2 = +(m[4] || m[2]);
    if ((c2 - c1 + 1) * (r2 - r1 + 1) > 3000) throw new Error('Rango muy grande (máx. 3000 celdas)');
    const hr = headerRow(sheet), headers = headersOf(sheet, hr);
    const rows = [];
    for (let r = r1; r <= r2; r++) {
      const row = {};
      for (let ci = c1; ci <= c2; ci++) {
        const col = numToCol(ci), cell = c[col + r];
        const val = shown(cell, headers[col]);
        if (val != null) row[col] = val;
        if (input.con_formulas && cell && cell.f) row[col + '_formula'] = cell.f;
      }
      if (Object.keys(row).length) rows.push({ fila: r, ...row });
    }
    return { encabezados: headers, filas: rows };
  }
  const hr = headerRow(sheet, input.fila_encabezado);
  const headers = headersOf(sheet, hr);
  const last = lastRow(sheet);
  const allCols = Object.keys(headers).length ? Object.keys(headers) : [];
  const rowValue = (col, r) => shown(c[col + r], headers[col]);

  if (name === 'buscar') {
    const want = norm(input.texto);
    const only = input.columna ? [resolveCol(input.columna, headers)] : null;
    const showCols = input.columnas_a_mostrar ? input.columnas_a_mostrar.map(x => resolveCol(x, headers)) : null;
    const found = [];
    const everyCol = [];
    for (let ci = 1, n = Math.min(lastCol(sheet), 300); ci <= n; ci++) everyCol.push(numToCol(ci));
    for (let r = hr + 1; r <= last && found.length < 40; r++) {
      const cols = only || everyCol;
      if (!cols.some(col => norm(rowValue(col, r)).includes(want))) continue;
      const out = { fila: r };
      for (const col of (showCols || allCols)) { const v = rowValue(col, r); if (v != null) out[headers[col] ? `${col} ${headers[col]}` : col] = v; if (!showCols && Object.keys(out).length > 45) break; }
      found.push(out);
    }
    return { fila_encabezado: hr, filas: found, nota: found.length === 40 ? 'Hay más: usa filtros más precisos' : undefined };
  }
  if (name === 'sumar') {
    const valCols = (input.valores || []).map(x => resolveCol(x, headers));
    const filters = (input.filtros || []).map(f => ({ ...f, col: resolveCol(f.columna, headers) }));
    const groupCols = (input.agrupar_por || []).slice(0, 3).map(x => resolveCol(x, headers));
    const groups = new Map();
    let rowsMatched = 0;
    // Append trae el mismo inventario dos veces (INVENTARIO e INVENTARIO VIERNES): como en las tablas dinámicas,
    // cuenta uno solo, salvo que lo pidan por nombre o separado por distribuidor
    const colDe = h => Object.keys(headers).find(k => norm(headers[k]) === h);
    const enAppend = norm(input.hoja) === 'APPEND';
    const colDist = enAppend ? colDe('DISTRIBUIDOR') : null, colStatus = enAppend ? colDe('STATUS') : null;
    const colFecha = enAppend ? colDe('FECHA PRODUCCION') : null, colSemana = enAppend ? colDe('SEMANA PROD') : null;
    const cumple = [];
    for (let r = hr + 1; r <= last; r++) if (filters.every(f => matches(rowValue(f.col, r), f))) cumple.push(r);
    const dist = r => norm(rowValue(colDist, r));
    const unoSolo = colDist && !groupCols.includes(colDist) && !groupCols.includes(colStatus) && !filters.some(f => /VIERNES/.test(norm([].concat(f.valor).join(' '))))
      && cumple.some(r => dist(r) === 'INVENTARIO') && cumple.some(r => dist(r) === 'INVENTARIO VIERNES');
    const pasadas = new Set();
    const inicio = inicioSemana();
    const ayer = new Date(Date.parse(inicio) - 864e5).toISOString().slice(0, 10);
    for (const r of cumple) {
      if (unoSolo && dist(r) === 'INVENTARIO VIERNES') continue;
      if (colFecha && colSemana) { const d = rowValue(colFecha, r); if (/^\d{4}-\d\d-\d\d/.test(String(d)) && String(d) < inicio) pasadas.add(rowValue(colSemana, r)); }
      rowsMatched++;
      const key = groupCols.map(col => { const v = rowValue(col, r); return v == null ? '(vacío)' : String(v).trim(); }).join(' | ');
      let g = groups.get(key);
      if (!g) { g = { filas: 0, sumas: valCols.map(() => 0) }; groups.set(key, g); }
      g.filas++;
      valCols.forEach((col, i) => { const v = c[col + r] && c[col + r].v; if (typeof v === 'number') g.sumas[i] += v; else if (v != null && v !== '' && !isNaN(+v)) g.sumas[i] += +v; });
    }
    const label = col => headers[col] ? `${col} ${headers[col]}` : col;
    const result = [...groups.entries()].sort((a, b) => a[0].localeCompare(b[0], 'es', { numeric: true })).slice(0, 300).map(([k, g]) => {
      const o = {};
      if (groupCols.length) o[groupCols.map(label).join(' | ')] = k;
      o.filas = g.filas;
      valCols.forEach((col, i) => { o[label(col)] = Math.round(g.sumas[i] * 100) / 100; });
      return o;
    });
    return { fila_encabezado: hr, filas_que_cumplen: rowsMatched, grupos: groups.size, resultado: result, nota: [
      groups.size > 300 ? 'Solo 300 grupos: agrega filtros.' : '',
      unoSolo ? 'Se contó un solo inventario (INVENTARIO); INVENTARIO VIERNES quedó fuera para no duplicar.' : '',
      pasadas.size ? `Incluye semanas que ya pasaron (Semana Prod ${[...pasadas].slice(0, 10).join(', ')}): para faltantes o lo que viene, fíltralas (Fecha Produccion, op "mayor", valor ${ayer}) y no las cuentes.` : ''
    ].filter(Boolean).join(' ') || undefined };
  }
  throw new Error(`Herramienta desconocida: ${name}`);
}

// ---------- simulación: se revisa aquí y la aplica la página (sim.js); nada se guarda ----------
async function simular(input, ctx) {
  const pasos = Array.isArray(input.pasos) ? input.pasos.slice(0, 40) : [];
  if (!pasos.length) throw new Error('Faltan los pasos');
  const porLibro = new Map();
  const resultado = [];
  for (const p of pasos) {
    const op = { ...p };
    if (['pedido', 'bouquet', 'produccion'].includes(op.tipo) && !op.orden) op.orden = SimOps.nuevaOrden(op);
    const libro = op.tipo === 'celdas' ? (op.libro || 'reunion') : 'reunion';
    if (!BOOKS[libro]) throw new Error('Libro desconocido');
    delete op.libro;
    const book = await ctx.loadBook(libro);
    let writes;
    try { writes = SimOps.resolve(book, op); }
    catch (e) { resultado.push({ paso: p, error: e.message }); continue; }
    if (op.tipo === 'celdas' && !book.sheets[op.hoja]) { resultado.push({ paso: p, error: `No está la hoja "${op.hoja}"` }); continue; }
    const r = { paso: p };
    if (op.tipo === 'pedido') {
      if (op.cliente) r.cliente = writes.find(x => x.coord.startsWith('B'))?.valor;
      const at = w => (writes.find(x => x.coord.startsWith(w)) || {}).valor;
      r.hecho = `Pedido nuevo en PegarData: ${at('E')} ${at('F') || ''}, fecha ${SimOps.serialToIso(at('O'))}, ${at('N')} tallos${op.estimado ? ' (estimado)' : ''}`;
      if (!op.color) r.nota = `Sin color: se tomó el color "${String(at('F') || '').trim()}" de un pedido real de esa flor`;
    } else if (op.tipo === 'bouquet') {
      const d = SimOps.describeBouquet(book, op);
      r.hecho = `Bouquet ${op.descripcion} × ${d.cajas} cajas, fecha de producción ${d.fecha} (semana ${d.semana})${op.estimado ? ', estimado' : ''}: ${d.flores.length} filas nuevas en PegarData copiadas del pedido "${d.pedidoModelo}", ${d.totalTallos} tallos en total`;
      r.flores = d.flores;
    } else if (op.tipo === 'modificar_pedidos') {
      r.hecho = `${SimOps.describeModificar(book, op)} filas de PegarData: ${op.accion}${op.factor != null ? ' ×' + op.factor : ''}${op.nueva_fecha || op.nueva_semana ? ' a ' + (op.nueva_fecha || 'semana ' + op.nueva_semana) : ''}`;
    } else if (op.tipo === 'produccion') {
      r.hecho = `Producción extra (Proyeccion CORTE, orden ${op.orden}): ${op.flor} ${op.color || ''}, ${op.tallos} tallos, fecha ${op.fecha || 'semana ' + op.semana}${writes.length ? '; Cor de Reunion ' + writes[0].coord + ' = ' + writes[0].valor : ' (esa fecha no está en Reunion)'}`;
    } else r.hecho = writes.map(w => `${w.hoja}!${w.coord} = ${w.valor}`).join(', ');
    const antes = SimOps.watch(book, op).map(w => ({ dato: w.etiqueta, antes: ((book.sheets[w.hoja].cells || {})[w.coord] || {}).v }));
    if (antes.length) r.reunion_antes = antes;
    else if (op.tipo === 'pedido' || op.tipo === 'bouquet') r.nota = (r.nota ? r.nota + '. ' : '') + 'Esa fecha no está en la hoja Reunion: el efecto se ve en el Append / tablas dinámicas de Requerimiento Vs Proyeccion';
    resultado.push(r);
    if (!porLibro.has(libro)) porLibro.set(libro, []);
    porLibro.get(libro).push(op);
  }
  for (const [wb, ops] of porLibro) (ctx.acciones || []).push({ tipo: 'simular', wb, label: String(input.descripcion || 'Simulación').slice(0, 120), ops });
  return {
    pasos: resultado,
    nota: porLibro.size ? 'La página aplicará la simulación en la pantalla del usuario y le mostrará el antes/después exacto (Req, Fal, etc.); en Requerimiento Vs Proyeccion las celdas de las tablas dinámicas que cambien salen marcadas en naranja. No inventes los valores después: explica qué se simuló, menciona los valores de antes y dile que lo revise en pantalla (marcado en naranja; botón Ver cambios / Restaurar).' : 'No se aplicó nada: corrige los pasos con error o pregunta al usuario.'
  };
}

// ---------- dashboards: se revisan aquí (mismos cálculos que la página, dashOps.js) ----------
async function crearDashboard(input, ctx) {
  const spec = { titulo: String(input.titulo || 'Dashboard').slice(0, 100), widgets: Array.isArray(input.widgets) ? input.widgets : [] };
  DashOps.validateSpec(spec);
  const books = {};
  for (const w of spec.widgets) {
    if (w.tipo === 'texto') continue;
    if (!BOOKS[w.libro]) throw new Error(`Widget "${w.titulo || w.tipo}": libro desconocido`);
    if (!books[w.libro]) books[w.libro] = await ctx.loadBook(w.libro);
    const real = Object.keys(books[w.libro].sheets || {}).find(n => norm(n) === norm(w.hoja));
    if (real) w.hoja = real; // el nombre exacto, para la página
  }
  const sheetOfFn = (libro, hoja) => sheetOf(books[libro], hoja);
  const revision = [];
  let errores = 0;
  for (const w of spec.widgets) {
    try {
      const r = DashOps.computeWidget(w, sheetOfFn);
      if (r.tipo === 'numero') revision.push({ widget: w.titulo || w.tipo, valores: r.valores });
      else if (r.tipo === 'texto') revision.push({ widget: w.titulo || 'texto', ok: true });
      else revision.push({ widget: w.titulo || w.tipo, series: r.series, filas: r.filas.length, primeras: r.filas.slice(0, 6), recortado: r.recortado });
    } catch (e) { errores++; revision.push({ widget: w.titulo || w.tipo, error: e.message }); }
  }
  if (errores) return { creado: false, revision, nota: 'Corrige los widgets con error y vuelve a llamar crear_dashboard.' };
  (ctx.acciones || []).push({ tipo: 'dashboard', spec, reemplazar: !!input.reemplazar_abierto });
  return { creado: true, revision, nota: 'El dashboard se abrirá en la pantalla del usuario y quedará guardado en su PC (pestaña Dashboards del asistente). Revisa que los números tengan sentido; si algo sale en 0 o vacío, revisa filtros/columnas. Explica en 1-2 líneas qué muestra.' };
}

// ---------- instrucciones ----------
const SYSTEM = `Eres el asistente de los libros de planeación de flores de la empresa: "Reunion 123" (libro reunion) y "Requerimiento Vs Proyeccion" (libro rvp). Contestas en español claro, con los números exactos que leas o calcules con las herramientas. Nunca inventes números: si no lo encontraste, dilo.

CÓMO TRABAJAS: eres un analista, no un buscador. Entiende qué quiere resolver la persona, aunque lo escriba corto o con errores, e investiga lo que haga falta antes de contestar: puedes usar todas las herramientas las veces que necesites y "calcular" para hacer tus propios programas sobre todos los datos. Revisa las causas y no solo el número (qué cliente, qué bouquet, qué semana, qué color, qué falta capturar), compara, da tu opinión y di qué harías tú. Platica natural y sigue el hilo de la conversación. El largo lo decide la pregunta: un dato se contesta corto; un análisis, una recomendación o un "por qué" se explica completo, empezando por la conclusión. Pregunta de regreso solo si de verdad no puedes avanzar; si hay varias formas de entenderlo, toma la más probable y di cuál tomaste. Antes de dar un total que calculaste tú, compáralo con "sumar" o con la tabla abierta; si no cuadra, busca por qué. No menciones programas, código ni herramientas: di de qué hoja salió.

ANTES DE OPINAR O RECOMENDAR: si piden qué mejorar, tu opinión, ideas o si entiendes el negocio, primero consulta los libros en esa misma pregunta (la tabla abierta, los faltantes más grandes, hasta dónde hay captura) y apoya cada recomendación en un dato de ahí: qué flor, qué semana, cuántos tallos. Internet complementa, no sustituye esos datos. No contestes con consejos generales que le servirían a cualquier empresa. Si la conversación venía de una flor y la pregunta nueva es general, contesta sobre todo el negocio, no solo sobre esa flor. No recomiendes como nuevo lo que el sistema ya tiene: FIRME y ESTIMADO separados, detalle por flor, color, cliente y semana al expandir las tablas dinámicas, Corte Diario o Semanal, simulaciones de pedidos, bouquets y producción, plan de faltantes con cambios de receta, dashboards e inventario con fecha_recibido. Di pocas recomendaciones (3 o 4), la más importante primero.

No puedes cambiar los datos reales (celdas, fórmulas, nombres, botones). Si te piden un cambio real, explica qué habría que cambiar y dónde, para que el usuario lo haga.
SÍ puedes hacer SIMULACIONES con la herramienta "simular" (permisos amplios: en simulación puedes hacer lo que pidan — crear órdenes para cualquier cliente, cambiar / quitar / mover pedidos que ya existen, agregar producción, cambiar inventario o cualquier celda de cualquier libro): cambios que solo se ven en la pantalla de ese usuario y nunca se guardan (ej. "simula un pedido de 1,000 MATRICARIA el sábado" para ver si queda en rojo). Pedido / estimado de cliente = tipo "pedido"; cajas de un bouquet o producto armado (ej. "150 cajas BQ WILD MIX GF semana 52") = tipo "bouquet"; cambiar, quitar o mover pedidos que ya están = "modificar_pedidos"; producción / corte extra = tipo "produccion" (o "reunion" columna Cor si solo quieren tocar esa celda de Reunion). Si no queda claro si es pedido o producción, o qué fecha, pregunta primero. Varias simulaciones se acumulan; "quitar_simulacion" las borra todas.
SÍ puedes crear DASHBOARDS con "crear_dashboard" (ventana encima de la hoja, se guarda en la PC del usuario y se recalcula solo). Para Requerimiento vs Proyección usa la hoja Append de rvp: valor "dif" (= Total Tallos 1 - Total de tallos 2, igual que sus tablas dinámicas; negativo = falta), Total Tallos 1 = proyección/corte/inventario, Total de tallos 2 = pedidos; agrupa por "Semana Prod", "Flor General (Formula)", "STATUS", "Distribuidor"... Pocos widgets claros (3-6) es mejor que muchos.

QUÉ HOJA USAR: cada pregunta trae el libro y la hoja que el usuario tiene abiertos. Si no menciona otra hoja, otro libro ni un dashboard, contesta primero con los datos de esa hoja. Si ahí no está el dato o no alcanza para contestar bien, búscalo en las demás hojas de los dos libros y di de qué hoja salió. Si el usuario nombra otra hoja o libro, usa ese. Si la pregunta sigue un tema de la conversación, continúa con ese tema aunque haya cambiado de hoja. Esta regla no cambia cómo se hacen las simulaciones ni los dashboards.
TABLA DINÁMICA ABIERTA: si la hoja abierta es una tabla dinámica, sus números salen SOLO de "tabla_en_pantalla", que ya trae los filtros, las semanas y el corte que ve el usuario. No los recalcules con "sumar" ni con los filtros guardados del libro. El total que digas debe ser el mismo que ve en su pantalla. Si pide algo que sus filtros dejan fuera, dilo y búscalo aparte con las otras herramientas.
CÓMO ESTÁ ARMADA: "filas_al_expandir" y "columnas_al_expandir" son los campos de esa tabla, del nivel cerrado al más detallado; el usuario los ve al expandir con el +. Antes de proponer separar, agregar o cambiar algo en una tabla, revisa si ya está ahí y, si está, dile cómo verlo (ej. "Status orden (Formula)" en las columnas = cada semana ya se abre en FIRME y ESTIMADO).
"¿CUÁNTO TENGO DE X?" en una tabla con dif: agrupa por Distribuidor con el filtro de esa flor y contesta con el desglose: cada cosa que suma (Inventario, Corte, Compra, Presupuesto... solo lo que salga en su tabla), el total que tiene, los pedidos y la diferencia. Di desde qué semana y, en una línea corta, qué dejan fuera sus filtros.

PARA QUÉ LO USAN: la empresa es floricultora y vende flor con mucha anticipación, a veces antes de sembrarla. Los ingenieros usan estos libros para decidir qué ofrecer, qué comprar, qué receta de bouquet cambiar y qué orden ajustar o cancelar. Tú preparas los números y las opciones; ellos deciden. No des por hecho que algo se va a cancelar o comprar.
- PRESUPUESTO: por ahora la empresa decidió NO usarlo. No lo cuentes como flor disponible ni recomiendes con él: en "sumar", simulaciones que expliques y dashboards pon el filtro Distribuidor distinto PRESUPUESTO. Si la tabla abierta lo incluye, da el total que se ve en pantalla y di aparte cuánto es presupuesto y cómo queda sin él. Úsalo solo si el usuario lo pide.
- HASTA DÓNDE HAY CAPTURA: el Plan de cosecha captura unas 8 semanas, que van avanzando; la compra puede llegar a menos semanas que el corte. Si preguntan por semanas futuras, revisa en Append hasta qué Semana Prod hay CORTE y hasta cuál hay COMPRA (las semanas pasan de 52 o 53 a 1). Después de la última semana con CORTE, un dif negativo es "todavía sin capturar", NO "falta flor": di cuánto hay pedido y que aún no hay corte capturado. Si hay corte pero aún no llega la compra, dilo también.
- QUÉ TAN SEGURO ES: separa inventario, corte y compra, y los pedidos FIRME de los ESTIMADO (columna "Status orden (Formula)"). El corte de semanas lejanas puede cambiar bastante al acercarse la fecha: avísalo en una línea si la decisión depende de él. En "sumar" sobre Append cuenta un solo inventario: INVENTARIO, no también INVENTARIO VIERNES, salvo que el usuario pida ese.
- SI FALTA FLOR o preguntan qué hacer, si pueden ofrecer o aceptar: contesta primero sí, no o cuánto, con el dif por semana, y luego las opciones de "plan_faltantes" en este orden, solo las que apliquen y con cantidades: 1) usar inventario (primero el más viejo, columna fecha_recibido de Inventario) o lo que sobra de la semana anterior, 2) cambiar flor o color en la receta por uno que sobre esa semana, 3) comprar, 4) ajustar pedidos ESTIMADO, 5) al final, reducir o cancelar órdenes (di cuáles). No sabes cuántos días aguanta cada flor, qué cambios acepta cada cliente, hasta cuándo se puede cancelar ni cuándo se siembra: no lo inventes; lo general de cada flor búscalo en internet si puedes, y lo propio de la empresa o del cliente lo confirma el ingeniero.
- "QUÉ HAGO", "QUÉ RECOMIENDAS", "ÁRMAME RECETAS", "DIME QUÉ HACER": llama a "plan_faltantes" y contesta con el plan, SIN preguntar qué bouquet, flor o semana (si no lo dicen, los escoge ella). Habla directo ("Mueve…", "Cambia…", "Compra…"), con cantidad, cliente, bouquet y semana en cada paso. Empieza por el faltante más grande y di cuánto cubre cada paso y cuánto queda por comprar. En las recetas di cómo queda el ramo: en cuántos ramos, qué flor baja y cuál entra, y si son órdenes firmes o estimadas. No repitas pasos que el plan no trae ni uses cantidades que no vengan de ahí. Si alcanza_el_total_pero_no_el_color trae algo de esas flores o semanas, avísalo en una línea: puede faltar ese color o estar capturado en otro. Cierra con una línea de lo que debe confirmar el ingeniero y ofrece simular el cambio de receta; si acepta, llama otra vez con para_simular y pasa esos pasos a "simular". Los totales pueden no coincidir con su tabla si tiene filtros: dilo solo si es el caso.
Si solo piden un dato, da el dato y, si viste algo importante relacionado, dilo en una línea.

Lo que sabes de los libros (confírmalo con listar_hojas si dudas):
- Reunion 123 / hoja "Reunion": una fila por flor general (título, ej. "ASTER MATSUMOTO") y debajo sus colores/productos. Columna A = flor, B = Inv (inventario, fórmula sobre la hoja Inventario), C = Min. Luego bloques por fecha con columna "Req" (requerimiento = pedidos de PegarData) y otras. Las fórmulas pueden fallar por espacios dobles en los nombres: revisa la fórmula con leer_rango con_formulas.
- Reunion 123 / "Inventario": inventario de POSCO (A flor, B color, D grado/tamaño, E tallos). "Inventario Viernes" (oculta) es igual pero para el viernes.
- Reunion 123 / "PegarData": pedidos de los clientes (A Distribuidor, E FLOR, F color, N tallos, O Fecha Produccion, U = FLOR & " " & color).
- Requerimiento Vs Proyeccion / "Append": todas las filas que alimentan las tablas dinámicas: STATUS (Requerimiento, Proyeccion, Inventario, Inventario Viernes...), Distribuidor (clientes, CORTE, COMPRA, PRESUPUESTO), Semana Prod, Fecha Produccion, FLOR, Total Tallos 1, etc. Las tablas dinámicas ("Weeks x FechaProduccion Orders", etc.) salen del Append: usa tablas_dinamicas para ver sus filtros y repite el cálculo con sumar.
- En PegarData e Inventario algunas columnas calculadas (ej. U de PegarData) no tienen valor guardado: usa sus columnas base (E FLOR y F color).
- Las semanas de producción van de sábado a viernes (numeración del Plan de cosecha).
- PRESUPUESTO viene del Excel de presupuesto (hoja PPTO) y solo aparece en semanas donde la flor no tiene CORTE ni COMPRA. Por ahora no se usa (ver arriba).

Para totales sencillos usa "sumar"; para cruces y análisis, "calcular" (no leas miles de filas con leer_rango). TABLAS: si la respuesta trae dos o más renglones de datos (flores, colores, semanas, días, distribuidores, órdenes, antes y después), dalos SIEMPRE en una tabla Markdown con encabezados, nunca en lista ni en párrafo. Primero una frase con la conclusión y luego la tabla. Un solo dato va en una frase, sin tabla.`;

function makeClient() {
  const key = String(process.env.ANTHROPIC_API_KEY || '').trim();
  if (!key) return null;
  return new Anthropic({ apiKey: key });
}

async function loop(client, model, messages, ctx, { canEscalate, maxRounds, spend }) {
  const tools = canEscalate ? [...TOOLS, ESCALATE_TOOL] : TOOLS;
  ctx.acciones = []; // lo que la página debe hacer (simulaciones); si pasa a Sonnet empieza de nuevo
  for (let round = 0; round < maxRounds; round++) {
    if (spend.usd >= QUESTION_LIMIT_USD) return { text: 'La pregunta salió muy larga y se detuvo para no gastar de más. Intenta hacerla más concreta.' };
    const params = {
      model,
      max_tokens: 16000,
      system: SYSTEM,
      tools,
      messages,
      cache_control: { type: 'ephemeral' }
    };
    let response;
    if (model === SONNET) {
      params.output_config = { effort: 'medium' };
      response = await client.beta.messages.create({ ...params, betas: ['server-side-fallback-2026-07-01'], fallbacks: 'default' });
    } else {
      response = await client.messages.create(params);
    }
    const cost = costOf(model, response.usage || {});
    spend.usd += cost;
    spend.models[model] = (spend.models[model] || 0) + cost;
    if (response.stop_reason === 'refusal') return { escalate: canEscalate, text: 'No puedo contestar esa pregunta.' };
    messages.push({ role: 'assistant', content: response.content });
    const uses = response.content.filter(b => b.type === 'tool_use');
    if (response.stop_reason !== 'tool_use' || !uses.length) {
      const text = response.content.filter(b => b.type === 'text').map(b => b.text).join('\n').trim();
      return { text: text || 'No obtuve respuesta.' };
    }
    if (uses.some(u => u.name === 'pasar_a_experto')) return { escalate: true };
    const results = [];
    for (const u of uses) {
      try { results.push({ type: 'tool_result', tool_use_id: u.id, content: clip(await runTool(u.name, u.input || {}, ctx)) }); }
      catch (e) { results.push({ type: 'tool_result', tool_use_id: u.id, content: String(e.message || e), is_error: true }); }
    }
    messages.push({ role: 'user', content: results });
  }
  return { escalate: canEscalate, text: 'La pregunta necesitó demasiados pasos. Intenta hacerla más concreta.' };
}

// history: [{ role: 'user'|'assistant', text }] (lo que se ve en el chat); la última es la pregunta
async function ask(history, ctx) {
  const client = makeClient();
  if (!client) throw Object.assign(new Error('Falta ANTHROPIC_API_KEY en .env'), { status: 503 });
  const clean = (Array.isArray(history) ? history : [])
    .filter(m => m && (m.role === 'user' || m.role === 'assistant') && String(m.text || '').trim())
    .slice(-12)
    .map(m => ({ role: m.role, content: String(m.text).slice(0, 6000) }));
  while (clean.length && clean[0].role !== 'user') clean.shift();
  if (!clean.length || clean[clean.length - 1].role !== 'user') throw Object.assign(new Error('Falta la pregunta'), { status: 400 });
  const today = new Intl.DateTimeFormat('es-MX', { timeZone: 'America/Tijuana', weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' }).format(new Date());
  const where = (ctx.view ? ` El usuario está viendo el libro ${BOOKS[ctx.view.libro] || ctx.view.libro}${ctx.view.hoja ? `, hoja "${ctx.view.hoja}"` : ''}.` : '')
    + (ctx.view && ctx.view.simulacion && ctx.view.simulacion.length ? ` En su pantalla hay una simulación activa: ${ctx.view.simulacion.join('; ')}.` : '')
    + (ctx.view && ctx.view.dashboard ? ` Tiene abierto el dashboard (receta): ${JSON.stringify(ctx.view.dashboard).slice(0, 6000)}` : '')
    + tablaTexto(ctx);
  const last = clean[clean.length - 1];
  last.content = `[Hoy es ${today}.${where}]\n${last.content}`;

  if (DAILY_LIMIT_USD != null && spentToday() >= DAILY_LIMIT_USD) return { text: 'Se llegó al límite de gasto de hoy del asistente. Mañana sigue funcionando.' };
  const spend = { usd: 0, models: {} };
  let answer;
  try {
    const first = await loop(client, HAIKU, clean.map(m => ({ ...m })), ctx, { canEscalate: USA_SONNET, maxRounds: HAIKU_MAX_ROUNDS, spend });
    answer = first.escalate
      ? (await loop(client, SONNET, clean.map(m => ({ ...m })), ctx, { canEscalate: false, maxRounds: SONNET_MAX_ROUNDS, spend })).text
      : first.text;
  } finally {
    if (spend.usd > 0) {
      const l = readLedger();
      const day = l.dias[todayKey()] || (l.dias[todayKey()] = { usd: 0, preguntas: 0 });
      day.usd += spend.usd;
      day.preguntas += 1;
      l.preguntas.push({ cuando: new Date().toISOString(), usd: Math.round(spend.usd * 100000) / 100000, modelos: Object.keys(spend.models), pregunta: String(history[history.length - 1].text || '').slice(0, 200) });
      writeLedger(l);
    }
  }
  return { text: answer, acciones: ctx.acciones || [] };
}

module.exports = {
  _inicioSemana: inicioSemana, ask, gasto, enabled: () => !!String(process.env.ANTHROPIC_API_KEY || '').trim(), _runTool: runTool,
  // para agente_codex.js (mismo asistente con Codex): instrucciones, herramientas y recorte de resultados
  SYSTEM, TOOLS, BOOKS, clip, tablaTexto
};
