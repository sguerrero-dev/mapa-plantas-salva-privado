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

async function geocode(q) {
  const u = 'https://nominatim.openstreetmap.org/search?' + new URLSearchParams({ q, format: 'json', limit: 1, countrycodes: 'co,ec' });
  await sleep(1100);
  const r = await fetch(u, { headers: { 'User-Agent': UA, 'Accept-Language': 'es' } });
  if (!r.ok) return null;
  const j = await r.json();
  return j[0] ? { lat: +(+j[0].lat).toFixed(5), lng: +(+j[0].lon).toFixed(5) } : null;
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
    let p = dir ? await geocode([dir, mun, dep, 'Colombia'].filter(Boolean).join(', ')) : null;
    ap = !p;
    if (!p) p = await geocode([mun, dep, 'Colombia'].filter(Boolean).join(', '));
    if (p) {
      ({ lat, lng } = p);
      console.log(`Ubicada: ${nombre} → ${lat}, ${lng}${ap ? ' (aproximada, por municipio)' : ''}`);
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
    planta: nombre, estado: /ejecuci/i.test(String(v('estado') ?? '')) ? 'En ejecución' : 'Activa',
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
