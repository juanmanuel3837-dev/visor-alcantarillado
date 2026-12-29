/*
 * Versión web del visor (celular / tablet / cualquier PC) — Alcantarillado Juliaca Etapa IV.
 *
 * Hace el trabajo de servidor_visor.py dentro del navegador: entra a OneDrive con la cuenta
 * Microsoft del dueño, lee el Excel de Campo, las fotos y datos_tecnicos.json, y responde a las
 * mismas consultas (/api/datos, /api/version, /api/fotos...) que el visor de la PC.
 * Visor.html no se modifica: preparar_web.py lo copia a web/index.html y le agrega este archivo.
 *
 * Solo LEE OneDrive: nunca modifica nada.
 * Prueba en la PC (con el visor local abierto): http://127.0.0.1:8765/web/index.html?prueba
 */
(() => {
  'use strict';
  const CFG = Object.assign({
    clientId: '',                                             // "Id. de aplicación (cliente)" de Azure (ver LEEME_web.txt)
    carpeta: 'Proyectos_Claude/Seguimiento Alcantarillado',   // ruta dentro de OneDrive
    excel: 'Campo/Base_Maestra_Buzones_Tramos_Alcantarillado.xlsx',
    fotos: 'Campo/Fotos',
    tecnicos: 'datos_tecnicos.json',
    historial: 'historial_cambios.csv',
    configMapa: 'config_mapa.json',
    revisarCadaS: 20,                                         // cada cuántos segundos se pregunta a OneDrive si el Excel cambió
  }, window.VISOR_WEB || {});

  const PRUEBA = /[?&]prueba\b/.test(location.search);
  const SCOPES = ['Files.Read'];
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const ORIG_FETCH = window.fetch.bind(window);

  // ---- mismas reglas que servidor_visor.py ----
  const EDIT = {'Estado real de obra': 'estado_real', '% Avance': 'avance', 'Fecha de actualización': 'fecha',
                'Responsable': 'responsable', 'Foto (nombre de archivo)': 'foto', 'Observaciones': 'obs'};
  const FIJOS = {
    Buzones: {'Código': 'codigo', 'Área de drenaje': 'area', 'Tipo de buzón': 'tipo', '¿Código de metrado?': 'en_metrado',
              'Estado planificado (diseño)': 'estado_plan', 'Este (UTM 19S)': 'este', 'Norte (UTM 19S)': 'norte',
              'Latitud': 'lat', 'Longitud': 'lon'},
    Tramos: {'Código': 'codigo', 'Área de drenaje': 'area', 'Diámetro / Tipo': 'tipo', '¿Código de metrado?': 'en_metrado',
             'Estado planificado (diseño)': 'estado_plan', 'Longitud efectiva (m)': 'long_ef', 'Longitud dibujada (m)': 'long_dib',
             'Este inicio': 'e0', 'Norte inicio': 'n0', 'Este fin': 'e1', 'Norte fin': 'n1',
             'Latitud (punto medio)': 'lat', 'Longitud (punto medio)': 'lon'},
  };
  const NUMS = new Set(['este', 'norte', 'e0', 'n0', 'e1', 'n1', 'lat', 'lon', 'long_ef', 'long_dib']);
  const CAMPO_LEGIBLE = Object.fromEntries(Object.entries(EDIT).map(([k, v]) => [v, k]));

  const p2 = n => String(n).padStart(2, '0');
  const sello = d => `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())} ${p2(d.getHours())}:${p2(d.getMinutes())}:${p2(d.getSeconds())}`;
  const ahora = () => sello(new Date());

  const STATE = {version: 0, leido: null, modificado: null, estado: 'cargando', mensaje: 'Conectando con OneDrive…',
                 editor: '', revisado: null, ultimos: 0, datos: null, cambios: []};
  let firma = null, revisando = null, fotos = new Map(), fotosHora = 0, tecTxt = null, cfgMapa = null;

  const guardar = (k, v) => { try { localStorage.setItem('visorWeb.' + k, JSON.stringify(v)); } catch (e) {} };
  const leer = k => { try { return JSON.parse(localStorage.getItem('visorWeb.' + k) || 'null'); } catch (e) { return null; } };

  // ================= acceso a OneDrive (Microsoft Graph) =================
  let msalApp = null, cuenta = null;
  const rutaGraph = rel => '/me/drive/root:/' + (CFG.carpeta + '/' + rel).split('/').filter(Boolean).map(encodeURIComponent).join('/');

  // Dirección registrada en Azure: la carpeta del sitio, sin "index.html" ni ?/# (si no, Microsoft rechaza la entrada)
  const RETORNO = location.origin + location.pathname.replace(/index\.html?$/i, '');
  const ES_LOCAL = location.protocol === 'file:' || /^(127\.0\.0\.1|localhost|\[::1\])$/.test(location.hostname);

  async function iniciarSesion() {
    if (PRUEBA) return;
    if (ES_LOCAL) {          // abierto desde la carpeta web\ de la PC: Microsoft solo acepta la dirección publicada
      const e = new Error('Este archivo es la copia de la PC. Abra el visor web desde su enlace:');
      e.enlace = CFG.urlWeb; throw e;
    }
    if (!CFG.clientId) throw new Error('Falta configurar clientId en config_web.js (ver LEEME_web.txt).');
    if (location.pathname !== location.pathname.replace(/index\.html?$/i, '')) {   // .../index.html -> .../
      location.replace(RETORNO + location.hash); return new Promise(() => {});
    }
    if (!window.msal) throw new Error('No cargó la librería de Microsoft (revise la conexión a internet).');
    msalApp = new msal.PublicClientApplication({
      auth: {clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/consumers',
             redirectUri: RETORNO},
      cache: {cacheLocation: 'localStorage'},
    });
    await msalApp.initialize();
    const r = await msalApp.handleRedirectPromise();
    cuenta = (r && r.account) || msalApp.getAllAccounts()[0] || null;
    if (!cuenta) { await pedirEntrar(); }        // muestra el botón y redirige a Microsoft (la página se recarga al volver)
    msalApp.setActiveAccount(cuenta);
  }

  async function token() {
    try {
      return (await msalApp.acquireTokenSilent({scopes: SCOPES, account: cuenta})).accessToken;
    } catch (e) {
      await msalApp.acquireTokenRedirect({scopes: SCOPES, account: cuenta});
      return new Promise(() => {});              // la página se va a Microsoft y vuelve
    }
  }

  async function graph(ruta) {
    const r = await ORIG_FETCH(GRAPH + ruta, {headers: {Authorization: 'Bearer ' + await token()}, cache: 'no-store'});
    if (r.status === 404) { const e = new Error('No encuentro en OneDrive: ' + decodeURIComponent(ruta.replace(/^.*root:\//, '').replace(/:.*$/, ''))); e.status = 404; throw e; }
    if (!r.ok) throw new Error('OneDrive respondió ' + r.status + (r.status === 429 ? ' (demasiadas consultas; espere un momento)' : ''));
    return r.json();
  }

  // Datos de un archivo: firma para saber si cambió, fecha, quién lo guardó y cómo descargarlo
  async function infoArchivo(rel) {
    if (PRUEBA) {
      const r = await ORIG_FETCH('../' + rel, {method: 'HEAD', cache: 'no-store'});
      if (!r.ok) { const e = new Error('No encuentro ' + rel); e.status = 404; throw e; }
      const lm = r.headers.get('Last-Modified');
      return {firma: lm + '|' + r.headers.get('Content-Length'), modificado: lm ? new Date(lm) : new Date(), por: '', url: '../' + rel};
    }
    const it = await graph(rutaGraph(rel));
    const u = it.lastModifiedBy && (it.lastModifiedBy.user || it.lastModifiedBy.application) || {};
    return {firma: it.cTag || it.eTag, modificado: new Date(it.lastModifiedDateTime), por: u.displayName || '',
            url: it['@microsoft.graph.downloadUrl']};
  }
  async function bajar(info) {
    const r = await ORIG_FETCH(info.url, {cache: 'no-store'});
    if (!r.ok) throw new Error('No se pudo descargar el archivo (' + r.status + ')');
    return r;
  }

  // ================= lectura del Excel (igual que leer_excel del servidor) =================
  function norm(c) {
    if (!c || c.v === undefined || c.v === null) return '';
    const v = c.v;
    if (c.t === 'n' && c.z && XLSX.SSF.is_date(c.z)) {
      const d = XLSX.SSF.parse_date_code(v);
      return `${d.y}-${p2(d.m)}-${p2(d.d)}`;
    }
    if (c.t === 'd' && v instanceof Date) return `${v.getFullYear()}-${p2(v.getMonth() + 1)}-${p2(v.getDate())}`;
    if (c.t === 'b') return v ? 'True' : 'False';
    if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(Math.round(v * 1e4) / 1e4);
    return String(v).trim();
  }
  function num(c) {
    if (!c || c.v === undefined || c.v === null || c.v === '') return null;
    const n = Number(typeof c.v === 'string' ? c.v.trim() : c.v);
    return Number.isFinite(n) ? n : null;
  }

  function leerExcel(buf) {
    const wb = XLSX.read(buf, {type: 'array', cellDates: false, cellNF: true, cellText: false, dense: false});
    const out = {};
    for (const [hoja, fijos] of Object.entries(FIJOS)) {
      const ws = wb.Sheets[hoja];
      if (!ws) throw new Error(`No encuentro la hoja '${hoja}' en el Excel.`);
      const R = XLSX.utils.decode_range(ws['!ref'] || 'A1');
      const celda = (r, c) => ws[XLSX.utils.encode_cell({r, c})];
      const cab = [];
      for (let c = R.s.c; c <= R.e.c; c++) cab.push(norm(celda(R.s.r, c)));
      const idx = {};
      for (const [nombre, clave] of Object.entries(fijos).concat(Object.entries(EDIT))) {
        const i = cab.indexOf(nombre);
        if (i < 0) throw new Error(`En la hoja ${hoja} falta la columna '${nombre}'.`);
        idx[clave] = R.s.c + i;
      }
      const lista = [];
      for (let r = R.s.r + 1; r <= R.e.r; r++) {
        const cc = celda(r, idx.codigo);
        if (!cc || cc.v === undefined || cc.v === null || cc.v === '') continue;
        const e = {fila: r + 1, hoja};
        for (const clave of Object.values(fijos)) { const x = celda(r, idx[clave]); e[clave] = NUMS.has(clave) ? num(x) : norm(x); }
        for (const clave of Object.values(EDIT)) e[clave] = norm(celda(r, idx[clave]));
        lista.push(e);
      }
      out[hoja] = lista;
    }
    out._editor = ((wb.Props && wb.Props.LastAuthor) || '').trim();
    return out;
  }

  // ================= historial de cambios (lo mismo que historial_cambios.csv, visto desde este equipo) =================
  const claveE = e => `${e.hoja}|${e.area}|${e.codigo}`;
  const hojas = d => Object.entries(d).filter(([k]) => !k.startsWith('_')).map(([, v]) => v);
  function snapshot(d) {
    const out = {};
    for (const h of hojas(d)) for (const e of h) {
      const v = {};
      for (const k of Object.values(EDIT)) if (e[k] !== '') v[k] = e[k];
      if (Object.keys(v).length) out[claveE(e)] = v;
    }
    return out;
  }
  function comparar(prev, d, por) {
    if (!prev) return [];
    const t = ahora(), cambios = [];
    for (const h of hojas(d)) for (const e of h) {
      const antes = prev[claveE(e)] || {};
      for (const campo of Object.values(EDIT)) {
        const a = antes[campo] || '', b = e[campo];
        if (a !== b) cambios.push({t, hoja: e.hoja, area: e.area, codigo: e.codigo, fila: e.fila, campo, antes: a, despues: b, por});
      }
    }
    return cambios;
  }
  function csvFilas(txt) {          // CSV con ; y comillas (historial_cambios.csv)
    const filas = []; let fila = [], campo = '', q = false;
    txt = txt.replace(/^\uFEFF/, '');
    for (let i = 0; i < txt.length; i++) {
      const ch = txt[i];
      if (q) { if (ch === '"') { if (txt[i + 1] === '"') { campo += '"'; i++; } else q = false; } else campo += ch; }
      else if (ch === '"') q = true;
      else if (ch === ';') { fila.push(campo); campo = ''; }
      else if (ch === '\n') { fila.push(campo.replace(/\r$/, '')); filas.push(fila); fila = []; campo = ''; }
      else campo += ch;
    }
    if (campo || fila.length) { fila.push(campo); filas.push(fila); }
    return filas;
  }
  async function historialPC() {    // lo que el visor de la PC ya registró (si existe en OneDrive)
    try {
      const info = await infoArchivo(CFG.historial);
      const f = csvFilas(await (await bajar(info)).text());
      const cab = f.shift() || [], col = n => cab.indexOf(n);
      const inv = Object.fromEntries(Object.entries(CAMPO_LEGIBLE).map(([k, v]) => [v, k]));
      return f.filter(r => r.length > 5).map(r => ({t: r[col('Detectado')], hoja: r[col('Hoja')], area: r[col('Área')],
        codigo: r[col('Código')], fila: r[col('Fila Excel')], campo: inv[r[col('Campo')]] || r[col('Campo')],
        antes: r[col('Antes')], despues: r[col('Después')], por: col('Guardado por (cuenta)') >= 0 ? r[col('Guardado por (cuenta)')] || '' : ''}));
    } catch (e) { return []; }
  }
  const porFecha = l => l.slice().sort((x, y) => String(y.t).localeCompare(String(x.t))).slice(0, 500);
  function unir(propios, pc) {      // junta lo visto en este equipo con el historial de la PC, sin contar dos veces el mismo cambio
    const k = c => [c.hoja, c.area, c.codigo, c.campo, c.antes, c.despues].join('|');
    const cuenta = new Map();
    for (const c of pc) cuenta.set(k(c), (cuenta.get(k(c)) || 0) + 1);
    const solo = propios.filter(c => { const n = cuenta.get(k(c)) || 0; if (n) { cuenta.set(k(c), n - 1); return false; } return true; });
    return porFecha(pc.concat(solo));
  }

  // ================= vigilancia del Excel =================
  async function revisar(forzar) {
    if (revisando) return revisando;
    revisando = (async () => {
      try {
        const info = await infoArchivo(CFG.excel);
        STATE.revisado = ahora();
        if (!forzar && info.firma === firma && STATE.datos) return;
        const datos = leerExcel(new Uint8Array(await (await bajar(info)).arrayBuffer()));
        const por = info.por || datos._editor || '';
        const prev = leer('snap');
        const nuevos = comparar(prev, datos, por);
        guardar('snap', snapshot(datos));
        const propios = porFecha((leer('cambios') || []).concat(nuevos));
        guardar('cambios', propios);
        if (!STATE.datos) STATE.cambios = unir(propios, await historialPC());
        else STATE.cambios = porFecha(STATE.cambios.concat(nuevos));
        firma = info.firma;
        Object.assign(STATE, {datos: Object.fromEntries(Object.entries(datos).filter(([k]) => !k.startsWith('_'))),
          editor: por, version: STATE.version + 1, leido: ahora(), modificado: sello(info.modificado),
          estado: 'ok', mensaje: '', ultimos: nuevos.length});
      } catch (e) {
        STATE.estado = 'error';
        STATE.mensaje = (e.status === 404 ? e.message + ' (revise "carpeta" en config_web.js).' : 'No pude leer el Excel de OneDrive: ' + e.message);
        console.error(e);
      } finally { revisando = null; }
    })();
    return revisando;
  }

  async function listarFotos() {
    if (Date.now() - fotosHora < 120000 && fotos.size) return;     // las direcciones de descarga duran ~1 h
    const m = new Map();
    try {
      if (PRUEBA) {
        const j = await (await ORIG_FETCH('../api/fotos', {cache: 'no-store'})).json();
        for (const n of j.fotos || []) m.set(n, {img: '../Fotos/' + encodeURIComponent(n), full: '../Fotos/' + encodeURIComponent(n)});
      } else {
        let url = rutaGraph(CFG.fotos) + ':/children?$top=999&$expand=thumbnails';
        while (url) {
          const j = await graph(url);
          for (const it of j.value || []) {
            if (!it.file) continue;
            const th = it.thumbnails && it.thumbnails[0];
            m.set(it.name, {img: (th && th.large && th.large.url) || it['@microsoft.graph.downloadUrl'], full: it.webUrl || it['@microsoft.graph.downloadUrl']});
          }
          url = j['@odata.nextLink'] ? j['@odata.nextLink'].replace(GRAPH, '') : null;
        }
      }
      fotos = m; fotosHora = Date.now();
    } catch (e) { console.warn('Fotos:', e); }
  }

  async function textoArchivo(rel) {
    try { return await (await bajar(await infoArchivo(rel))).text(); } catch (e) { return null; }
  }

  // ================= respuestas a las consultas del visor (mismo formato que el servidor) =================
  const json = o => new Response(JSON.stringify(o), {status: 200, headers: {'Content-Type': 'application/json; charset=utf-8'}});
  const campos = ks => Object.fromEntries(ks.map(k => [k, STATE[k]]));
  let listo;

  // ================= fondo de Google (igual que google_sesion del servidor) =================
  // La clave NO está en GitHub: se lee de config_mapa.json en OneDrive, después de entrar con la cuenta.
  // Si existe "google_api_key_web" se usa esa; si no, la misma "google_api_key" de la PC.
  const GSESION = {};
  async function leerCfgMapa() {
    if (cfgMapa === null) {
      let c = {};
      try {
        if (PRUEBA) {        // el servidor local no entrega config_mapa.json, pero sí la clave dentro de la sesión
          const j = await (await ORIG_FETCH('../api/mapa/google/session?tipo=satelite', {cache: 'no-store'})).json();
          c = {google_api_key: j.key || ''};
        } else {
          const leerlo = async () => (await bajar(await infoArchivo(CFG.configMapa))).text();
          const txt = await leerlo().catch(() => new Promise(r => setTimeout(r, 1500)).then(leerlo));   // un reintento
          c = JSON.parse(txt.replace(/^\uFEFF/, ''));
        }
      } catch (e) {
        console.warn('config_mapa.json:', e.message);
        if (window.toast) window.toast('Fondo de Google desactivado: no pude leer config_mapa.json de OneDrive (' + e.message + ')', 12000);
      }
      cfgMapa = c || {};
    }
    return cfgMapa;
  }
  async function claveGoogle() {
    const c = await leerCfgMapa();
    return String(c.google_api_key_web || c.google_api_key || '').replace(/[\u200b-\u200d\ufeff\u00a0\s"']/g, '');
  }
  async function googleSesion(tipo) {
    const key = await claveGoogle();
    if (!key) return {error: 'Falta la API key de Google en config_mapa.json'};
    const s = GSESION[tipo];
    if (s && s.vence > Date.now() / 1000 + 3600) return s;
    const capas = tipo === 'hibrido' ? {layerTypes: ['layerRoadmap'], overlay: false} : {};
    let msg = '';
    for (const base of [{mapType: 'satellite', language: 'es-419', region: 'PE'}, {mapType: 'satellite'}]) {
      try {
        const r = await ORIG_FETCH('https://tile.googleapis.com/v1/createSession?key=' + encodeURIComponent(key),
          {method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(Object.assign({}, base, capas))});
        const j = await r.json();
        if (r.ok && j.session) return GSESION[tipo] = {session: j.session, tileWidth: j.tileWidth || 256, key, vence: Number(j.expiry) || Date.now() / 1000 + 86400};
        const e = j.error || {}, motivos = (e.details || []).map(d => d.reason);
        msg = `Google respondió ${r.status}: ${e.message || ''}`;
        if (motivos.some(m => /REFERRER|IP_ADDRESS/.test(m || ''))) msg += ` — La clave tiene una restricción que no permite este sitio. Agregue ${location.origin}/* en Google Cloud > Credenciales.`;
        if (r.status !== 400 && r.status !== 404) break;
      } catch (e) { msg = 'No se pudo contactar a Google (revise la conexión a internet).'; }
    }
    return {error: msg};
  }
  async function googleViewport(q) {
    const s = await googleSesion(q.get('tipo') || 'satelite');
    if (s.error) return s;
    const a = new URLSearchParams({session: s.session, key: s.key});
    for (const k of ['zoom', 'north', 'south', 'east', 'west']) a.set(k, q.get(k) || '');
    try { return await (await ORIG_FETCH('https://tile.googleapis.com/tile/v1/viewport?' + a)).json(); }
    catch (e) { return {error: 'sin conexión con Google'}; }
  }

  async function responder(p, method, q) {
    await listo;
    if (p.endsWith('/api/version')) return json(Object.assign(campos(['version', 'leido', 'modificado', 'estado', 'mensaje', 'editor', 'revisado']), {ahora: ahora()}));
    if (p.endsWith('/api/datos')) return json(Object.assign(campos(['version', 'leido', 'modificado', 'estado', 'mensaje', 'ultimos', 'editor', 'revisado']),
      {ahora: ahora(), datos: STATE.datos, cambios: STATE.cambios.slice(0, 300)}));
    if (p.endsWith('/api/releer')) { revisar(true); return json({ok: true, ahora: ahora()}); }
    if (p.endsWith('/api/fotos')) { await listarFotos(); return json({fotos: [...fotos.keys()].filter(n => /\.(jpe?g|png|webp|gif)$/i.test(n)).sort()}); }
    if (p.endsWith('/api/mapa/config')) {
      const c = (await leerCfgMapa()).capa_propia || {};
      return json({google: !!(await claveGoogle()), propia: (c.url || '').trim() ? c : null});
    }
    if (p.endsWith('/api/mapa/google/session')) return json(await googleSesion(q.get('tipo') || 'satelite'));
    if (p.endsWith('/api/mapa/google/viewport')) return json(await googleViewport(q));
    if (p.endsWith('/datos_tecnicos.json')) {
      if (tecTxt === null) tecTxt = await textoArchivo(CFG.tecnicos);
      return tecTxt === null ? new Response('', {status: 404}) : new Response(tecTxt, {status: 200, headers: {'Content-Type': 'application/json'}});
    }
    if (p.endsWith('/Visor.html') && method === 'HEAD') return new Response(null, {status: 200});
    return null;
  }

  window.fetch = async (input, init) => {
    const u = new URL(typeof input === 'string' ? input : input.url, location.href);
    if (u.origin === location.origin) {
      const r = await responder(u.pathname, ((init && init.method) || (input && input.method) || 'GET').toUpperCase(), u.searchParams);
      if (r) return r;
    }
    return ORIG_FETCH(input, init);
  };

  // ================= pantalla de entrada y ajustes de textos =================
  function aviso(html, boton) {
    let d = document.getElementById('webAviso');
    if (!d) {
      d = document.createElement('div'); d.id = 'webAviso';
      d.style.cssText = 'position:fixed;inset:0;z-index:9999;background:rgba(15,23,42,.72);display:flex;align-items:center;justify-content:center;padding:16px';
      (document.body || document.documentElement).appendChild(d);
    }
    d.innerHTML = `<div style="background:#fff;color:#1e293b;max-width:420px;border-radius:12px;padding:22px;font:15px/1.5 -apple-system,Segoe UI,Arial,sans-serif;box-shadow:0 10px 40px rgba(0,0,0,.3)">${html}</div>`;
    if (boton) {
      const b = document.createElement('button'); b.type = 'button'; b.textContent = boton.texto;
      b.style.cssText = 'margin-top:14px;width:100%;min-height:46px;border:0;border-radius:8px;background:#2563eb;color:#fff;font-size:16px;font-weight:600;cursor:pointer';
      b.onclick = boton.accion; d.firstChild.appendChild(b);
    }
    return d;
  }
  const quitarAviso = () => { const d = document.getElementById('webAviso'); if (d) d.remove(); };
  const cuerpo = () => document.body ? Promise.resolve() : new Promise(r => document.addEventListener('DOMContentLoaded', r, {once: true}));

  async function pedirEntrar() {
    await cuerpo();
    aviso('<b style="font-size:17px">Visor de seguimiento</b><br>Para ver el avance, entre con la cuenta Microsoft donde está la carpeta de OneDrive. Solo se pide una vez en este equipo.',
      {texto: 'Entrar con Microsoft', accion: () => msalApp.loginRedirect({scopes: SCOPES, prompt: 'select_account'})});
    return new Promise(() => {});
  }

  function ajustarTextos() {
    const p = document.querySelector('header p');
    if (p) p.textContent = 'Alcantarillado Juliaca Etapa IV · versión web' + (window.VISOR_VERSION ? ' del ' + window.VISOR_VERSION : '') + ': lee el Excel directo de OneDrive y se actualiza sola';
    const b = document.getElementById('btnReleer');
    if (b) b.title = 'Pregunta ahora a OneDrive si el Excel cambió';
    const det = document.getElementById('estadoDet');
    if (det) det.title = `Cómo llega un cambio: 1) quien edita guarda el Excel (en la app de Excel u OneDrive se guarda solo en la nube) · 2) esta página pregunta a OneDrive cada ${CFG.revisarCadaS} s. No necesita la PC de la oficina encendida.`;
    const n = document.querySelector('.note');
    if (n) n.textContent = n.textContent.replace('cuando OneDrive trae el Excel nuevo', 'cuando el Excel cambia en OneDrive');
    if (PRUEBA) document.title = '[PRUEBA] ' + document.title;
  }

  document.addEventListener('DOMContentLoaded', () => {
    ajustarTextos();
    // textos que hablan de "esta PC"
    const t0 = window.toast;
    if (typeof t0 === 'function') window.toast = (msg, ms) => t0(String(msg)
      .replace('el Excel de esta PC es el mismo', 'el Excel en OneDrive es el mismo')
      .replace('falta que OneDrive lo descargue en esta PC.', 'espere unos segundos a que se guarde en la nube.')
      .replace('Para usar este botón, reinicie el servidor del visor (Ctrl+C y ejecutarlo de nuevo).', 'No se pudo consultar OneDrive.')
      .replace(/ · Detalle: \S+\/diagnostico/, ''), ms);
    const m0 = window.mostrarEstado;
    if (typeof m0 === 'function') window.mostrarEstado = j => {
      m0(j);
      const det = document.getElementById('estadoDet');
      if (det && j.estado === 'ok') {
        const rev = j.revisado ? j.revisado.slice(11, 19) : '—';
        det.textContent = `OneDrive revisado ${rev} (cada ${CFG.revisarCadaS} s) · leído ${j.leido ? j.leido.slice(11, 19) : '—'}`;
      }
    };
    // fotos: en la PC salen de la carpeta Fotos; aquí, de OneDrive
    const l0 = window.llenarPanel;
    if (typeof l0 === 'function') window.llenarPanel = function () {
      const r = l0.apply(this, arguments);
      for (const a of document.querySelectorAll('#pFoto a')) {
        const img = a.querySelector('img');
        const n = decodeURIComponent((a.getAttribute('href') || '').replace(/^Fotos\//, ''));
        const f = fotos.get(n);
        if (!f) continue;
        a.href = f.full;
        if (img) img.src = f.img;
      }
      return r;
    };
  });

  // ================= arranque =================
  listo = (async () => {
    try {
      await iniciarSesion();
      await cuerpo();
      aviso('<b>Leyendo el Excel de OneDrive…</b><br><span style="color:#64748b">La primera vez puede tardar unos segundos.</span>');
      await Promise.all([revisar(true), listarFotos()]);
      quitarAviso();
    } catch (e) {
      STATE.estado = 'error'; STATE.mensaje = e.message;
      await cuerpo();
      const t = s => String(s).replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]));
      if (e.enlace) aviso(`<b>Abra el visor desde su enlace</b><br>${t(e.message)}<br><a href="${t(e.enlace)}" style="word-break:break-all">${t(e.enlace)}</a>
        <br><span style="color:#64748b;font-size:13px">Para probar en esta PC sin Microsoft, con el visor local abierto: http://127.0.0.1:8765/web/index.html?prueba</span>`,
        {texto: 'Ir al visor web', accion: () => { location.href = e.enlace; }});
      else aviso('<b>No se pudo abrir el visor web</b><br>' + t(e.message), {texto: 'Reintentar', accion: () => location.reload()});
    }
  })();

  // Revisión periódica (y al volver a la pestaña, p. ej. al desbloquear el celular)
  listo.then(() => {
    setInterval(() => { if (!document.hidden) revisar(false); }, CFG.revisarCadaS * 1000);
    document.addEventListener('visibilitychange', () => { if (!document.hidden) revisar(false); });
  });
})();
