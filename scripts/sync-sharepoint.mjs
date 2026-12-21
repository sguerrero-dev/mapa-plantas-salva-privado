// Lee la lista de SharePoint con las plantas, ubica en el mapa las que tienen
// dirección nueva o cambiada, guarda las coordenadas en la lista y escribe plantas.json.
import { readFile, writeFile } from 'node:fs/promises';

const { AZ_TENANT_ID, AZ_CLIENT_ID, AZ_CLIENT_SECRET, SP_SITE, SP_LIST } = process.env;
for (const [k, v] of Object.entries({ AZ_TENANT_ID, AZ_CLIENT_ID, SP_SITE, SP_LIST }))
  if (!v) { console.warn(`Falta ${k}: todavía no está configurada la conexión con SharePoint. No se hace nada.`); process.exit(0); }

const G = 'https://graph.microsoft.com/v1.0';
const UA = 'mapa-plantas-salva (github.com/sguerrero-dev/mapa-plantas-salva-privado)';
const sleep = ms => new Promise(r => setTimeout(r, ms));

// Sin secretos: GitHub entrega un token propio (OIDC) que Microsoft acepta por la credencial federada
async function assertion() {
  const { ACTIONS_ID_TOKEN_REQUEST_URL: u, ACTIONS_ID_TOKEN_REQUEST_TOKEN: t } = process.env;
  if (!u || !t) throw new Error('Falta permiso id-token en el flujo de GitHub');
  const r = await fetch(u + '&audience=api://AzureADTokenExchange', { headers: { Authorization: 'Bearer ' + t } });
  return (await r.json()).value;
}
async function token() {
  const cred = AZ_CLIENT_SECRET ? { client_secret: AZ_CLIENT_SECRET }
    : { client_assertion_type: 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer', client_assertion: await assertion() };
  const r = await fetch(`https://login.microsoftonline.com/${AZ_TENANT_ID}/oauth2/v2.0/token`, {
    method: 'POST',
    body: new URLSearchParams({ client_id: AZ_CLIENT_ID, ...cred, grant_type: 'client_credentials', scope: 'https://graph.microsoft.com/.default' }),
  });
  const j = await r.json();
  if (!j.access_token) throw new Error('No se pudo iniciar sesión en Microsoft: ' + (j.error_description || j.error));
  return j.access_token;
}
const tk = await token();
async function g(path, opt = {}) {
  const r = await fetch(path.startsWith('http') ? path : G + path, { ...opt, headers: { Authorization: 'Bearer ' + tk, 'Content-Type': 'application/json', ...(opt.headers || {}) } });
  if (!r.ok) throw new Error(`${opt.method || 'GET'} ${path} → ${r.status} ${await r.text()}`);
  return r.status === 204 ? null : r.json();
}

// Sitio y lista
const site = await g(`/sites/${SP_SITE}`);
const lists = await g(`/sites/${site.id}/lists?$select=id,displayName&$top=500`);
const list = lists.value.find(l => l.displayName.trim().toLowerCase() === SP_LIST.trim().toLowerCase());
if (!list) throw new Error(`No encontré la lista "${SP_LIST}" en ${site.webUrl}`);
const base = `/sites/${site.id}/lists/${list.id}`;

// Columnas: se buscan por nombre, sin importar tildes, mayúsculas ni espacios
const norm = s => String(s).replace(/_x[0-9a-f]{4}_/gi, m => String.fromCharCode(parseInt(m.slice(2, 6), 16)))
  .normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');
const cols = (await g(`${base}/columns`)).value;
// Ajusta el valor al tipo de la columna (número, Sí/No o texto)
const asCol = (name, val) => { const c = cols.find(c => c.name === name) || {};
  if (c.boolean) return typeof val === 'boolean' ? val : !!val;
  if (c.number) return Number(val);
  return typeof val === 'boolean' ? (val ? 'Sí' : 'No') : String(val); };
const ALIAS = {
  planta: ['planta', 'nombre', 'title', 'titulo'], estado: ['estado'], kwp: ['kwp', 'potencia', 'potenciakwp'],
  bat: ['bateriakwh', 'bateria', 'almacenamiento', 'almacenamientokwh'], dir: ['direccion'], mun: ['municipio', 'ciudad'],
  dep: ['departamento'], om: ['enoym', 'oym', 'om', 'enom', 'mantenimiento'], lat: ['latitud', 'lat'], lng: ['longitud', 'lng', 'lon'],
  ap: ['aproximada', 'ubicacionaproximada'], desde: ['operaciondesde', 'enoperaciondesde'], mon: ['monitoreo', 'fuente'], ub: ['direccionubicada'],
};
const C = {};
for (const [k, al] of Object.entries(ALIAS)) {
  for (const a of al) { const c = cols.find(c => norm(c.name) === a || norm(c.displayName) === a); if (c) { C[k] = c.name; break; } }
}
// Si existe una columna "Planta", esa es el nombre; si no, el Título
C.planta = cols.find(c => c.name === 'Planta') ? 'Planta' : 'Title';
console.log('Columnas encontradas:', C);
for (const k of ['planta', 'estado', 'dir', 'mun']) if (!C[k]) throw new Error(`Falta la columna ${ALIAS[k][0]} en la lista`);

// Elementos
let items = [], next = `${base}/items?expand=fields&$top=500`;
while (next) { const r = await g(next); items.push(...r.value); next = r['@odata.nextLink']; }

const num = v => (v === null || v === undefined || v === '' ? null : Number(String(v).replace(',', '.')));
const yes = v => v === true || /^(s[ií]|si|yes|true|1)$/i.test(String(v ?? '').trim());

const ZONA = ['road', 'suburb', 'neighbourhood', 'quarter', 'city_district', 'city', 'town', 'village', 'municipality', 'county', 'state', 'hamlet', 'residential', 'postcode', 'region', 'country'];
async function nomi(params) {
  await sleep(1100); // límite de uso de OpenStreetMap: 1 consulta por segundo
  const r = await fetch('https://nominatim.openstreetmap.org/search?' + new URLSearchParams({ format: 'json', countrycodes: 'co,ec', ...params }), { headers: { 'User-Agent': UA, 'Accept-Language': 'es' } });
  return r.ok ? r.json() : [];
}
// Búsqueda libre. aprox = true si solo encontró la calle, el barrio o el municipio
async function geocode(q) {
  const j = await nomi({ q, limit: 1 });
  return j[0] ? { lat: +(+j[0].lat).toFixed(5), lng: +(+j[0].lon).toFixed(5), aprox: ZONA.includes(j[0].addresstype) } : null;
}
// Direcciones colombianas "Calle 82 # 53-86": se busca el cruce de las dos vías
const TIPO = { calle: 'Calle', cl: 'Calle', cll: 'Calle', clle: 'Calle', carrera: 'Carrera', cra: 'Carrera', kr: 'Carrera', kra: 'Carrera', cr: 'Carrera', crr: 'Carrera',
  diagonal: 'Diagonal', dg: 'Diagonal', diag: 'Diagonal', transversal: 'Transversal', tv: 'Transversal', tr: 'Transversal', trans: 'Transversal', avenida: 'Avenida', av: 'Avenida', avda: 'Avenida' };
const CRUCE = { Calle: 'Carrera', Diagonal: 'Carrera', Carrera: 'Calle', Transversal: 'Calle', Avenida: null };
function parseDir(d) {
  const m = d.normalize('NFD').replace(/[\u0300-\u036f]/g, '').match(/(calle|clle|cll|cl|carrera|cra|crr|kra|kr|cr|diagonal|diag|dg|transversal|trans|tv|tr|avenida|avda|av)\.?\s*(\d+\s*[a-z]?(?:\s*bis)?)\s*(?:#|no\.?|n°|nº|n)\s*(\d+\s*[a-z]?)\s*-\s*\d+/i);
  if (!m) return null;
  const t = TIPO[m[1].toLowerCase()], c = CRUCE[t];
  const n = x => x.replace(/\s+/g, '').toUpperCase().replace('BIS', ' Bis');
  return c ? { a: `${t} ${n(m[2])}`, b: `${c} ${n(m[3])}` } : null;
}
const flat = g => g.type === 'LineString' ? [g.coordinates] : g.type === 'MultiLineString' ? g.coordinates : [];
const same = (x, y) => { const n = String(x || '').replace(/\s+/g, '').toLowerCase(), v = y.replace(/\s+/g, '').toLowerCase(); return n === v || n === 'avenida' + v || n === 'av' + v || n === 'av.' + v; };
async function lineas(via, mun, dep) {
  const q = v => nomi({ q: [v, mun, dep, 'Colombia'].filter(Boolean).join(', '), limit: 50, polygon_geojson: 1, dedupe: 0 });
  const j = [...await q(via), ...await q('Avenida ' + via)];
  return j.filter(x => same(x.name, via)).flatMap(x => flat(x.geojson));
}
function cruce(A, B) {
  const k = 111320, cos = Math.cos((A[0]?.[0]?.[1] || 10) * Math.PI / 180), P = ([lng, lat]) => [lng * k * cos, lat * k];
  const out = (x, y, aprox, como) => ({ lat: +(y / k).toFixed(5), lng: +(x / k / cos).toFixed(5), aprox, como });
  // 1) Las dos vías se tocan: cruce exacto
  const segPt = (p, a, b) => { const dx = b[0] - a[0], dy = b[1] - a[1], L = dx * dx + dy * dy; let t = L ? ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / L : 0; t = Math.max(0, Math.min(1, t)); return [a[0] + t * dx, a[1] + t * dy]; };
  let best = { d: Infinity };
  for (const la of A) for (const lb of B) for (let i = 1; i < la.length; i++) for (let j = 1; j < lb.length; j++) {
    const a1 = P(la[i - 1]), a2 = P(la[i]), b1 = P(lb[j - 1]), b2 = P(lb[j]);
    for (const [p, s1, s2] of [[a1, b1, b2], [a2, b1, b2], [b1, a1, a2], [b2, a1, a2]]) {
      const q = segPt(p, s1, s2), d = Math.hypot(p[0] - q[0], p[1] - q[1]);
      if (d < best.d) best = { d, x: (p[0] + q[0]) / 2, y: (p[1] + q[1]) / 2 };
    }
}
  if (best.d < 60) return out(best.x, best.y, false, 'cruce de vías');
  // 2) En el mapa falta un tramo: se prolongan las vías desde sus extremos
  const inter = (p1, p2, q1, q2) => { const r = [p2[0] - p1[0], p2[1] - p1[1]], s = [q2[0] - q1[0], q2[1] - q1[1]], den = r[0] * s[1] - r[1] * s[0]; if (Math.abs(den) < 1e-9) return null; const t = ((q1[0] - p1[0]) * s[1] - (q1[1] - p1[1]) * s[0]) / den, u = ((q1[0] - p1[0]) * r[1] - (q1[1] - p1[1]) * r[0]) / den; return { t, u, x: p1[0] + t * r[0], y: p1[1] + t * r[1] }; };
  const e = (t, first, last, L) => t >= 0 && t <= 1 ? 0 : (t < 0 && first) ? -t * L : (t > 1 && last) ? (t - 1) * L : Infinity;
  let ext = { d: Infinity };
  for (const la of A) for (const lb of B) {
    const a = la.map(P), b = lb.map(P);
    for (let i = 1; i < a.length; i++) for (let j = 1; j < b.length; j++) {
      const I = inter(a[i - 1], a[i], b[j - 1], b[j]); if (!I) continue;
      const d = e(I.t, i === 1, i === a.length - 1, Math.hypot(a[i][0] - a[i - 1][0], a[i][1] - a[i - 1][1])) + e(I.u, j === 1, j === b.length - 1, Math.hypot(b[j][0] - b[j - 1][0], b[j][1] - b[j - 1][1]));
      if (d < ext.d) ext = { d, x: I.x, y: I.y };
    }
}
  if (ext.d < 150) return out(ext.x, ext.y, false, 'cruce de vías');
  if (ext.d < 900) return out(ext.x, ext.y, true, 'cruce estimado');
  return best.d < 250 ? out(best.x, best.y, true, 'cruce estimado') : null;
}
async function ubicar(dir, mun, dep) {
  const v = dir && parseDir(dir);
  if (v) {
    const A = await lineas(v.a, mun, dep), B = A.length ? await lineas(v.b, mun, dep) : [];
    const c = A.length && B.length ? cruce(A, B) : null;
    if (c) return c;
  }
  const p = dir ? await geocode([dir, mun, dep, 'Colombia'].filter(Boolean).join(', ')) : null;
  if (p && !(v && p.aprox)) return p;
  const m = await geocode([mun, dep, 'Colombia'].filter(Boolean).join(', '));
  return p || (m && { ...m, aprox: true });
}

const plantas = [];
let escritas = 0, sinPermiso = false;
for (const it of items) {
  const f = it.fields, v = k => (C[k] ? f[C[k]] : undefined);
  const nombre = String(v('planta') ?? '').trim();
  if (!nombre) continue;
  const dir = String(v('dir') ?? '').trim(), mun = String(v('mun') ?? '').trim(), dep = String(v('dep') ?? '').trim();
  const clave = [dir, mun, dep].filter(Boolean).join(', ');
  let lat = num(v('lat')), lng = num(v('lng')), ap = yes(v('ap'));
  // Se ubica si no tiene coordenadas, o si cambió la dirección desde la última vez
  const cambio = C.ub && String(v('ub') ?? '').trim() !== clave;
  if ((lat === null || lng === null || cambio) && clave) {
    const p = await ubicar(dir, mun, dep);
    if (p) {
      ({ lat, lng } = p); ap = p.aprox;
      console.log(`Ubicada: ${nombre} → ${lat}, ${lng}${ap ? ' (aproximada)' : ''}`);
      if (!sinPermiso && C.lat && C.lng) {
        const body = { [C.lat]: asCol(C.lat, lat), [C.lng]: asCol(C.lng, lng) };
        if (C.ap) body[C.ap] = asCol(C.ap, ap);
        if (C.ub) body[C.ub] = asCol(C.ub, clave);
        try { await g(`${base}/items/${it.id}/fields`, { method: 'PATCH', body: JSON.stringify(body) }); escritas++; }
        catch (e) { sinPermiso = true; console.warn('No pude guardar las coordenadas en la lista (¿permiso de solo lectura?):', e.message); }
      }
    } else console.warn(`No encontré la dirección de ${nombre}: ${clave}`);
  }
  if (lat === null || lng === null) continue;
  plantas.push({
    id: Number(it.id), planta: nombre, estado: /ejecuci/i.test(String(v('estado') ?? '')) ? 'En ejecución' : 'Activa',
    kwp: num(v('kwp')) ?? 0, bateria_kwh: num(v('bat')) ?? 0, direccion: dir, municipio: mun, departamento: dep,
    om: yes(v('om')), lat, lng, aproximada: ap, operacion_desde: String(v('desde') ?? '').slice(0, 10), monitoreo: String(v('mon') ?? ''),
  });
}

let antes = null;
try { antes = JSON.parse(await readFile('plantas.json', 'utf8')); } catch {}
if (antes && JSON.stringify(antes.plantas) === JSON.stringify(plantas)) { console.log('Sin cambios.'); process.exit(0); }
const hoy = new Date().toLocaleDateString('en-CA', { timeZone: 'America/Bogota' });
await writeFile('plantas.json', JSON.stringify({ actualizado: hoy, fuente: 'sharepoint', plantas }, null, 1) + '\n');
console.log(`plantas.json actualizado: ${plantas.length} plantas, ${escritas} coordenadas guardadas en la lista.`);
