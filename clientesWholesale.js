// ============================================================================
// CLIENTES DENTRO DE "WHOLESALE"
//   En POSCO varios clientes se capturan con Cust Name = WHOLESALE; el nombre real va en el No. del pedido,
//   escrito a mano junto con el PO y la fecha: "Dr Delphinium - ARM 13914" -> "Dr. Delphinium (WHOLESALE)".
//   Las sucursales van separadas (Bill Doran Madison no es Bill Doran Portland), decidido el 2026-12-30.
//   Un nombre que no está en la lista sale tal cual, sin PO ni fecha; si no trae nombre: "WHOLESALE sin nombre".
// ============================================================================
const BILL = [[/EVEN?R?FLORA|CHICAGO/, 'Everflora Chicago'], [/MADISON/, 'Madison'], [/PORTLAN/, 'Portland'], [/SPRINGFIELD/, 'Springfield'],
  [/HERRIN/, 'Herrin'], [/DALLAS/, 'Dallas'], [/SAN ANTONIO/, 'San Antonio'], [/PEORIA/, 'Peoria'], [/GREEN BAY/, 'Green Bay']];
const FALCON = [[/\bAZ\b/, 'AZ'], [/\bLGB\b/, 'LGB'], [/\bTX\b/, 'TX']];
const WFS = [[/SPOKANE/, 'Spokane'], [/TACOMA/, 'Tacoma'], [/BOISE/, 'Boise']];
const HT = [[/HOUSTON/, 'Houston'], [/PHOENIX/, 'Phoenix']];
const TFS = [[/RA?OANOKE/, 'Roanoke']];
// [cómo se reconoce, nombre, sucursales]
const LISTA = [
  [/\bBILL DORAN/, 'Bill Doran', BILL],
  [/\bFALCON FARMS/, 'Falcon Farms', FALCON],
  [/\bWFS\b|WASHINGTON ?FLORAL|^SPOKANE/, 'WFS', WFS],
  [/\bH&T\b/, 'H&T Wholesale Flowers', HT],
  [/\bALLEN'?S?\b/, "Allen's Flowers and Plants"],
  [/\bALLURE\b/, 'Allure'],
  [/ARIZONA FLO(RAL|WER) EXCHANGE/, 'Arizona Floral Exchange'],
  [/BAICH/, 'Baich & Skinner'],
  [/BAY ?STATE/, 'BayState'],
  [/BLOOMOLOGY/, 'Bloomology Global'],
  [/DELPHINIUM/, 'Dr. Delphinium'],
  [/\bENSIGN\b/, 'Ensign Wholesale Florist'],
  [/FIRST CHOICE FLORAL/, 'First Choice Floral'],
  [/FLORA ?FRESH/, 'Florafresh Inc'],
  [/HARDIN/, "Hardin's Liberty"],
  [/HEROMAN/, "Heroman's Florist"],
  [/JET ?FRESH/, 'Jet Fresh Flower Distributors'],
  [/LAS VEGAS/, 'Las Vegas Floral Wholesale'],
  [/MEX ?Y ?CAN/, 'Mex y Can USA'],
  [/\bOBERER|\bOBRER/, "Oberer's Flowers"],
  [/PERRI FARMS|ON TIME FRESH/, 'On Time Fresh / A. Perri Farms'],
  [/POTOMAC/, 'Potomac Floral Wholesale'],
  [/RED MOU?NTAIN/, 'Red Mountain'],
  [/SHAMROCK/, 'Shamrock Wholesale Florist'],
  [/\bWRIGHT FLORAL/, 'Sieck Wright Floral Products'],
  [/\bSIECK\b/, 'Sieck Floral Distributing'],
  [/STEMLINE/, 'Stemline Wholesale'],
  [/\bTFS\b|TENN\w*SS?EE? FLORIST/, 'Tennessee Florist Supply', TFS],
  [/WE GOT FLOWERS/, 'We Got Flowers']
];

// pedidos sin nombre: se reconocen por la forma de su PO (confirmado el 2026-12-30)
const POR_PO = [[/\bPO-USA-\d/, 'Mex y Can USA'], [/\bPO ?# ?\d{6}MA\b/, 'BayState']];

const limpio = s => String(s ?? '').replace(/[´`’‘]/g, "'").replace(/\s+/g, ' ').trim();

// quita PO, folios, fechas y palabras de captura; deja el nombre
function sinPO(s) {
  return s
    .replace(/\b(SAMPLES?|MUESTRAS?|ESTIMADO)\b/gi, ' ')
    .replace(/\bPO-USA-\d+/gi, ' ')
    .replace(/\bP\.?O\.?\s*[-#:]*\s*(?=\w*\d)[\w-]+/gi, ' ')
    .replace(/\b(K2K|ARM|FLT|DEF)\s*#?\s*\d*\b/gi, ' ')
    .replace(/\b\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}\b/g, ' ')
    .replace(/#\s*\d+/g, ' ').replace(/\b[WP]?\d+(-\d+)?\b/gi, ' ')
    .replace(/\((\s|\d)*\)/g, ' ')
    .replace(/\s*,(\s*,)+/g, ',').replace(/\s+/g, ' ').replace(/^[\s,.\-/#]+|[\s,.\-/#]+$/g, '');
}

function clienteWholesale(no) {
  const t = limpio(no);
  const M = t.toUpperCase();
  for (const [re, nombre, sucursales] of LISTA) {
    if (!re.test(M)) continue;
    const s = sucursales && sucursales.find(([r]) => r.test(M));
    return `${nombre}${s ? ` ${s[1]}` : ''} (WHOLESALE)`;
  }
  const n = sinPO(t);
  if (n && !/^(WHOLESALE|WS)$/i.test(n)) return `${n.slice(0, 90)} (WHOLESALE)`;
  const po = POR_PO.find(([re]) => re.test(M));
  return po ? `${po[1]} (WHOLESALE)` : 'WHOLESALE sin nombre';
}
const esWholesale = cust => /^WHOLESALE$/i.test(limpio(cust));

module.exports = { clienteWholesale, esWholesale };
