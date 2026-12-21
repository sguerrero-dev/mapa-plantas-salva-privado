// Agregar planta desde el mapa: ubica por dirección (mientras se escribe), por GPS o tocando el mini-mapa,
// y la guarda en la lista "Plantas mapa" de SharePoint con la cuenta de Microsoft de Salva.
(() => {
  const CFG = {
    clientId: '2276e179-9f82-424b-b10e-16d90e34a587',
    tenant: 'ef96ce33-bf4b-40b7-9954-1838a49c0f36',
    site: 'salvaenergy.sharepoint.com:/sites/SalvaEnergy-FlujodeTrabajo',
    list: 'Plantas mapa',
    scopes: ['https://graph.microsoft.com/Sites.ReadWrite.All'],
  };
  const DEPS = ['Atlántico', 'Bolívar', 'Magdalena', 'Sucre', 'Córdoba', 'Cesar', 'La Guajira', 'Antioquia', 'Cundinamarca', 'Santander'];
  const $ = (s, r = document) => r.querySelector(s);
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  // ---------- Ubicación (OpenStreetMap) ----------
  const ZONA = ['road', 'suburb', 'neighbourhood', 'quarter', 'city_district', 'city', 'town', 'village', 'municipality', 'county', 'state', 'hamlet', 'residential', 'postcode', 'region', 'country'];
  let lastCall = 0;
  async function nomi(path, params) {
    const wait = 1100 - (Date.now() - lastCall); if (wait > 0) await sleep(wait);
    lastCall = Date.now();
    const r = await fetch(`https://nominatim.openstreetmap.org/${path}?` + new URLSearchParams({ format: 'json', 'accept-language': 'es', ...params }));
    return r.ok ? r.json() : null;
  }
  const TIPO = { calle: 'Calle', cl: 'Calle', cll: 'Calle', clle: 'Calle', carrera: 'Carrera', cra: 'Carrera', kr: 'Carrera', kra: 'Carrera', cr: 'Carrera', crr: 'Carrera', diagonal: 'Diagonal', dg: 'Diagonal', diag: 'Diagonal', transversal: 'Transversal', tv: 'Transversal', tr: 'Transversal', trans: 'Transversal' };
  const CRUCE = { Calle: 'Carrera', Diagonal: 'Carrera', Carrera: 'Calle', Transversal: 'Calle' };
  function parseDir(d) {
    const m = d.normalize('NFD').replace(/[\u0300-\u036f]/g, '').match(/(calle|clle|cll|cl|carrera|cra|crr|kra|kr|cr|diagonal|diag|dg|transversal|trans|tv|tr)\.?\s*(\d+\s*[a-z]?(?:\s*bis)?)\s*(?:#|no\.?|n°|nº|n)\s*(\d+\s*[a-z]?)\s*-\s*\d+/i);
    if (!m) return null;
    const t = TIPO[m[1].toLowerCase()], n = x => x.replace(/\s+/g, '').toUpperCase().replace('BIS', ' Bis');
    return { a: `${t} ${n(m[2])}`, b: `${CRUCE[t]} ${n(m[3])}` };
  }
  const flat = g => g.type === 'LineString' ? [g.coordinates] : g.type === 'MultiLineString' ? g.coordinates : [];
  const same = (x, y) => { const n = String(x || '').replace(/\s+/g, '').toLowerCase(), v = y.replace(/\s+/g, '').toLowerCase(); return n === v || n === 'avenida' + v || n === 'av' + v || n === 'av.' + v; };
  async function lineas(via, mun, dep) {
    const q = v => nomi('search', { q: [v, mun, dep, 'Colombia'].filter(Boolean).join(', '), limit: 50, polygon_geojson: 1, dedupe: 0, countrycodes: 'co,ec' }).then(j => j || []);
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
    const p = dir ? await libre([dir, mun, dep, 'Colombia'].filter(Boolean).join(', ')) : null;
    if (p && !(v && p.aprox)) return { ...p, como: p.aprox ? 'zona aproximada' : 'dirección' };
    const m = await libre([mun, dep, 'Colombia'].filter(Boolean).join(', '));
    return p ? { ...p, como: 'zona aproximada' } : m ? { ...m, aprox: true, como: 'centro del municipio' } : null;
  }
  async function inversa(lat, lng) {
    const j = await nomi('reverse', { lat, lon: lng, zoom: 18, addressdetails: 1 });
    const a = j?.address || {};
    return {
      dir: [a.road, a.house_number].filter(Boolean).join(' # ') || a.neighbourhood || a.suburb || '',
      mun: a.city || a.town || a.village || a.municipality || a.county || '',
      dep: (a.state || '').replace(/^Departamento (de |del )?/i, ''),
    };
  }

  // ---------- Interfaz ----------
  const st = document.createElement('style');
  st.textContent = `
  .addp{cursor:pointer;background:var(--g)!important;color:#fff!important;border-color:var(--g)!important;font-weight:600}
  dialog.ap{border:1.5px solid var(--g);background:var(--panel);color:var(--ink);padding:0;width:min(760px,96vw);max-height:94vh;border-radius:6px}
  dialog.ap::backdrop{background:rgba(0,0,0,.55)}
  .ap form{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:16px;padding:18px}
  @media(max-width:700px){.ap form{grid-template-columns:minmax(0,1fr)}}
  .ap h2{grid-column:1/-1;display:flex;justify-content:space-between;align-items:center}
  .ap label{display:block;font-size:13px;color:var(--mute);margin-bottom:8px}
  .ap input,.ap select{display:block;width:100%;margin-top:3px;font:inherit;font-size:15px;min-height:40px;padding:0 10px;border:1px solid var(--line);background:var(--bg);color:var(--ink);border-radius:4px}
  .ap .row{display:grid;grid-template-columns:1fr 1fr;gap:8px}
  .ap label.ck{display:flex;align-items:center;gap:10px;color:var(--ink);font-size:14px;margin-top:6px}.ap label.ck input{display:inline-block;flex:none;width:20px;height:20px;min-height:0;margin:0;padding:0}
  #apMap{height:340px;border:1px solid var(--line);background:var(--sea)}
  .ap .gps{width:100%;margin-top:8px}
  .ap .est{font-size:13px;min-height:40px;margin:8px 0 0;color:var(--mute)}
  .ap .est b{color:var(--gd)}
  .ap .acts{grid-column:1/-1;display:flex;gap:8px;justify-content:flex-end;align-items:center}
  .ap .acts .msg{flex:1;font-size:14px}
  .ap .leaflet-control-layers{font-size:13px;color:#222}.ap .leaflet-control-layers input{display:inline-block;width:auto;min-height:0;height:auto;margin:0 4px 0 0;padding:0}.ap .leaflet-control-layers label{display:block;margin:2px 0;color:#222;font-size:13px}
  .ap .ok{background:var(--g);color:#fff;border-color:var(--g);font-weight:600}
  .ap .err{color:#c0392b}`;
  document.head.appendChild(st);

  const dlg = document.createElement('dialog');
  dlg.className = 'ap';
  dlg.innerHTML = `<form method="dialog" novalidate>
   <h2><span class="apT">Agregar planta</span> <button type="button" data-x aria-label="Cerrar">✕</button></h2>
   <div>
    <label>Nombre de la planta *<input name="planta" required autocomplete="off"></label>
    <div class="row">
     <label>Estado<select name="estado"><option>Activa</option><option>En ejecución</option></select></label>
     <label>kWp *<input name="kwp" type="number" step="0.01" min="0" required inputmode="decimal"></label>
    </div>
    <label>Dirección *<input name="dir" placeholder="Ej: Calle 72 # 54-30" autocomplete="off"></label>
    <div class="row">
     <label>Municipio *<input name="mun" value="Barranquilla" autocomplete="off"></label>
     <label>Departamento<input name="dep" value="Atlántico" list="apDeps" autocomplete="off"></label>
    </div>
    <div class="row">
     <label>Batería kWh<input name="bat" type="number" step="0.1" min="0" value="0" inputmode="decimal"></label>
     <label>En operación desde<input name="desde" type="date"></label>
    </div>
    <label class="ck"><input type="checkbox" name="om"> En O&amp;M (mantenimiento)</label>
   </div>
   <div>
    <div id="apMap" aria-label="Ubicación de la planta"></div>
    <button type="button" class="gps">📍 Usar mi ubicación (GPS)</button>
    <p class="est" aria-live="polite">Escribe la dirección y el punto se ubica solo. También puedes tocar el mapa o arrastrar el punto.</p>
   </div>
   <div class="acts"><span class="msg" aria-live="polite"></span><button type="button" data-x>Cancelar</button><button type="submit" class="ok">Guardar planta</button></div>
  </form><datalist id="apDeps">${DEPS.map(d => `<option value="${d}">`).join('')}</datalist>`;
  document.body.appendChild(dlg);
  const f = $('form', dlg), est = $('.est', dlg), msg = $('.msg', dlg);
  dlg.querySelectorAll('[data-x]').forEach(b => b.onclick = () => dlg.close());

  let mini, pin, pos = null; // pos = {lat,lng,aprox,como}
  function marcar(p, centrar = true) {
    pos = p;
    if (!pin) { pin = L.marker([p.lat, p.lng], { draggable: true }).addTo(mini); pin.on('dragend', () => { const ll = pin.getLatLng(); marcar({ lat: +ll.lat.toFixed(6), lng: +ll.lng.toFixed(6), aprox: false, como: 'punto ajustado a mano' }, false); }); }
    else pin.setLatLng([p.lat, p.lng]);
    if (centrar) mini.setView([p.lat, p.lng], p.aprox ? 14 : 17);
    est.innerHTML = `<b>${p.aprox ? 'Ubicación aproximada' : 'Ubicada'}</b> (${esc(p.como)}): ${p.lat.toFixed(5)}, ${p.lng.toFixed(5)}. ${p.aprox ? 'Revisa en el satélite y arrastra el punto al techo de la planta.' : 'Confirma en el satélite; si hace falta, arrastra el punto.'}`;
  }
  let editId = null;
  function abrir(raw) {
    f.reset(); pos = null; porGps = false; seq++; msg.textContent = ''; $('.ok', dlg).disabled = false;
    editId = raw && raw.id ? raw.id : null;
    $('.apT', dlg).textContent = editId ? 'Editar planta' : 'Agregar planta';
    $('.ok', dlg).textContent = editId ? 'Guardar cambios' : 'Guardar planta';
    est.textContent = 'Escribe la dirección y el punto se ubica solo. También puedes tocar el mapa o arrastrar el punto.';
    dlg.showModal();
    if (!mini) {
      mini = L.map('apMap', { zoomControl: true, attributionControl: false }).setView([10.99, -74.81], 12);
      const calles = L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19 });
      const sat = L.layerGroup([
        L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19 }),
        L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19 }),
        L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Transportation/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19, opacity: .8 }),
      ]).addTo(mini);
      L.control.layers({ 'Satélite': sat, 'Calles': calles }, null, { collapsed: false, position: 'topright' }).addTo(mini);
      mini.on('click', e => marcar({ lat: +e.latlng.lat.toFixed(6), lng: +e.latlng.lng.toFixed(6), aprox: false, como: 'punto marcado en el mapa' }, false));
    }
    setTimeout(() => {
      mini.invalidateSize();
      if (raw) {
        f.planta.value = raw.planta || ''; f.estado.value = /ejecuci/i.test(raw.estado || '') ? 'En ejecución' : 'Activa';
        f.kwp.value = raw.kwp ?? ''; f.bat.value = raw.bateria_kwh ?? 0; f.dir.value = raw.direccion || ''; f.mun.value = raw.municipio || '';
        f.dep.value = raw.departamento || ''; f.om.checked = !!raw.om; f.desde.value = /^\d{4}-\d{2}-\d{2}$/.test(raw.operacion_desde || '') ? raw.operacion_desde : '';
        marcar({ lat: +raw.lat, lng: +raw.lng, aprox: !!raw.aproximada, como: 'ubicación guardada' });
      } else if (pin) { mini.removeLayer(pin); pin = null; mini.setView([10.99, -74.81], 12); }
    }, 50);
    f.planta.focus();
  }

  // Ubicar mientras se escribe la dirección
  let t, seq = 0, porGps = false;
  const auto = () => {
    clearTimeout(t);
    const dir = f.dir.value.trim(), mun = f.mun.value.trim();
    if (!dir || !mun || porGps) return;
    t = setTimeout(async () => {
      const my = ++seq; est.textContent = 'Buscando la dirección…';
      try { const p = await ubicar(dir, mun, f.dep.value.trim()); if (my !== seq) return; p ? marcar(p) : (est.textContent = 'No encontré esa dirección. Toca el mapa para marcar el punto.'); }
      catch { if (my === seq) est.textContent = 'No pude buscar la dirección. Toca el mapa para marcar el punto.'; }
    }, 900);
  };
  ['dir', 'mun', 'dep'].forEach(n => f[n].addEventListener('input', () => { porGps = false; auto(); }));

  // GPS
  $('.gps', dlg).onclick = () => {
    if (!navigator.geolocation) { est.textContent = 'Este navegador no tiene GPS.'; return; }
    est.textContent = 'Leyendo el GPS…';
    navigator.geolocation.getCurrentPosition(async g => {
      const lat = +g.coords.latitude.toFixed(6), lng = +g.coords.longitude.toFixed(6);
      porGps = true; seq++;
      marcar({ lat, lng, aprox: g.coords.accuracy > 150, como: `GPS, precisión ±${Math.round(g.coords.accuracy)} m` });
      try { const a = await inversa(lat, lng); if (!f.dir.value.trim() && a.dir) f.dir.value = a.dir; if (a.mun) f.mun.value = a.mun; if (a.dep) f.dep.value = a.dep; } catch {}
    }, e => { est.textContent = e.code === 1 ? 'No diste permiso al GPS. Actívalo en el navegador o escribe la dirección.' : 'No pude leer el GPS. Escribe la dirección o toca el mapa.'; },
    { enableHighAccuracy: true, timeout: 20000, maximumAge: 0 });
  };

  // ---------- Microsoft / SharePoint ----------
  let pca;
  async function token() {
    if (!pca) {
      pca = new msal.PublicClientApplication({ auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + CFG.tenant, redirectUri: location.origin + location.pathname }, cache: { cacheLocation: 'localStorage' }, system: { iframeHashTimeout: 8000 } });
      await pca.initialize();
    }
    const acc = pca.getAllAccounts()[0];
    // 1) Sesión ya guardada en este navegador
    if (acc) { try { return (await pca.acquireTokenSilent({ scopes: CFG.scopes, account: acc })).accessToken; } catch {} }
    // 2) Sesión de Microsoft 365 ya abierta en el navegador: entra sin preguntar
    try { return (await pca.ssoSilent({ scopes: CFG.scopes, loginHint: localStorage.getItem('mapa-usuario') || undefined })).accessToken; } catch {}
    // 3) Solo si no hay ninguna: ventana de inicio de sesión (una sola vez por navegador)
    const r = await pca.acquireTokenPopup({ scopes: CFG.scopes, prompt: 'select_account' });
    try { localStorage.setItem('mapa-usuario', r.account.username); } catch {}
    return r.accessToken;
  }
  async function lista() {
    const tk = await token(), H = { Authorization: 'Bearer ' + tk, 'Content-Type': 'application/json' };
    const g = async (u, o = {}) => { const r = await fetch('https://graph.microsoft.com/v1.0' + u, { ...o, headers: H }); if (!r.ok) throw new Error(r.status === 403 ? 'no tienes permiso para editar la lista' : r.status + ' ' + (await r.text()).slice(0, 200)); return r.status === 204 ? null : r.json(); };
    const site = await g(`/sites/${CFG.site}?$select=id`);
    const lists = await g(`/sites/${site.id}/lists?$select=id,displayName&$top=200`);
    const list = lists.value.find(l => l.displayName === CFG.list);
    return { g, base: `/sites/${site.id}/lists/${list.id}/items` };
  }
  // Avisa al sincronizador para que todos vean el cambio en 1-2 minutos
  const publicar = () => { try { fetch('https://mapa-plantas-sync.notificaciones-salvaenergy.workers.dev/sync', { mode: 'no-cors', keepalive: true }); } catch {} };
  async function guardar(fields, id) {
    const { g, base } = await lista();
    setTimeout(publicar, 1500);
    return id ? g(`${base}/${id}/fields`, { method: 'PATCH', body: JSON.stringify(fields) }) : g(base, { method: 'POST', body: JSON.stringify({ fields }) });
  }
  const cambio = (id, c) => { try { const k = 'plantas-cambios', o = JSON.parse(localStorage.getItem(k) || '{}'); o[id] = { t: Date.now(), ...c }; localStorage.setItem(k, JSON.stringify(o)); } catch {} };
  async function borrar(raw) {
    if (!confirm(`¿Borrar la planta "${raw.planta}"?\n\nSe quita del mapa y de la lista (queda en la papelera de reciclaje de SharePoint).`)) return;
    try {
      const { g, base } = await lista();
      await g(`${base}/${raw.id}`, { method: 'DELETE' });
      publicar();
      cambio(raw.id, { borrada: true });
      location.reload();
    } catch (err) { alert('No se pudo borrar: ' + (err.message || err)); }
  }

  f.addEventListener('submit', async e => {
    e.preventDefault();
    const v = n => f[n].value.trim(), num = n => Number(String(f[n].value).replace(',', '.')) || 0;
    if (!v('planta') || !f.kwp.value || !v('mun') || (!v('dir') && !porGps && !editId)) { msg.innerHTML = '<span class="err">Faltan el nombre, los kWp, la dirección o el municipio.</span>'; return; }
    if (!pos) { msg.innerHTML = '<span class="err">Todavía no hay ubicación: espera a que se ubique, usa el GPS o toca el mapa.</span>'; return; }
    const btn = $('.ok', dlg); btn.disabled = true; msg.textContent = 'Guardando… (si te lo pide, inicia sesión con tu cuenta de Salva)';
    const dir = v('dir'), mun = v('mun'), dep = v('dep');
    try {
      const res = await guardar({
        Title: v('planta'), Estado: f.estado.value, kWp: num('kwp'), BateriakWh: num('bat'), Direccion: dir, Municipio: mun, Departamento: dep,
        EnOyM: f.om.checked, Latitud: pos.lat, Longitud: pos.lng, Aproximada: !!pos.aprox, OperacionDesde: f.desde.value || '',
        DireccionUbicada: [dir, mun, dep].filter(Boolean).join(', '),
      }, editId);
      // Se muestra ya en este navegador; para todos aparece con la próxima sincronización
      const nueva = { planta: v('planta'), estado: f.estado.value, kwp: num('kwp'), bateria_kwh: num('bat'), direccion: dir, municipio: mun, departamento: dep, om: f.om.checked, lat: pos.lat, lng: pos.lng, aproximada: !!pos.aprox, operacion_desde: f.desde.value || '', monitoreo: '', pendiente: Date.now() };
      if (editId) { const { pendiente, ...v } = nueva; cambio(editId, { v }); }
      else { nueva.id = res && res.id ? Number(res.id) : undefined; try { const k = 'plantas-nuevas', a = JSON.parse(localStorage.getItem(k) || '[]'); a.push(nueva); localStorage.setItem(k, JSON.stringify(a)); } catch {} }
      msg.textContent = editId ? 'Cambios guardados.' : 'Guardada. Ya está en la lista; todos la verán en el mapa en unos minutos.';
      setTimeout(() => location.reload(), 1200);
    } catch (err) {
      btn.disabled = false;
      msg.innerHTML = `<span class="err">No se pudo guardar: ${esc(/user_cancelled|popup/i.test(err.message || err.errorCode || '') ? 'se cerró el inicio de sesión.' : (err.message || err))}</span>`;
    }
  });

  // Marcar o quitar O&M con un clic desde la ventanita de la planta
  document.addEventListener('change', async e => {
    const ck = e.target.closest('[data-om]'); if (!ck) return;
    const p = window.__pl && window.__pl[ck.dataset.om]; if (!p || !p.raw || !p.raw.id) return;
    const lab = ck.closest('.omck'), val = ck.checked;
    lab && lab.classList.add('busy');
    try {
      await guardar({ EnOyM: val }, p.raw.id);
      p.om = val; p.raw.om = val;
      const { pendiente, ...v } = p.raw; cambio(p.raw.id, { v });
      if (window.__refresh) window.__refresh(p.i);
    } catch (err) {
      ck.checked = !val;
      alert('No se pudo cambiar O&M: ' + (err.message || err));
    } finally { lab && lab.classList.remove('busy'); }
  });

  // Pasar entre Activa y En ejecución con un clic
  document.addEventListener('change', async e => {
    const ck = e.target.closest('[data-ej]'); if (!ck) return;
    const p = window.__pl && window.__pl[ck.dataset.ej]; if (!p || !p.raw || !p.raw.id) return;
    const lab = ck.closest('.omck'), val = ck.checked, estado = val ? 'En ejecución' : 'Activa';
    lab && lab.classList.add('busy');
    try {
      const f = { Estado: estado }; if (val && p.om) f.EnOyM = false;
      await guardar(f, p.raw.id);
      p.s = val ? 3 : 1; p.raw.estado = estado; if (val) { p.om = false; p.raw.om = false; }
      const { pendiente, ...v } = p.raw; cambio(p.raw.id, { v });
      if (window.__refresh) window.__refresh(p.i);
    } catch (err) {
      ck.checked = !val;
      alert('No se pudo cambiar el estado: ' + (err.message || err));
    } finally { lab && lab.classList.remove('busy'); }
  });

  document.addEventListener('click', e => {
    if (e.target.closest('.addp')) { e.preventDefault(); abrir(); return; }
    const ed = e.target.closest('[data-ed]'), del = e.target.closest('[data-del]');
    const p = (ed || del) && window.__pl && window.__pl[(ed || del).dataset[ed ? 'ed' : 'del']];
    if (p && p.raw) { e.preventDefault(); ed ? abrir(p.raw) : borrar(p.raw); }
  });
})();
