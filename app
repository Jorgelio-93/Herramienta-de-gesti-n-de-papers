'use strict';
/* Mi biblioteca médica — app para celular y tableta.
   Modo OneDrive: entra con la cuenta Microsoft y lee "Articulos (orden)" con Microsoft Graph.
   Modo local: cuando la sirve el gestor de la PC (pruebas), usa su API. */

const $ = (s, r = document) => r.querySelector(s);
const LOCAL = !String(window.TOKEN).startsWith('__');
const ESTADOS = [['por_leer', 'Por leer', '◷'], ['leyendo', 'Leyendo', '◑'], ['leido', 'Leído', '✓']];
const NOMBRE_ESTADO = Object.fromEntries(ESTADOS.map(([k, t]) => [k, t]));
const POR_PAGINA = 150;

// ------------------------------------------------------------------ configuración
const CLIENT_ID = '78c5841a-72d4-4541-b72b-72f45b4760c7';   // Id. de aplicación registrado en Microsoft Entra (no es secreto)
const cfg = Object.assign({ clientId: CLIENT_ID, ruta: 'Escritorio/Articulos (orden)', equipo: '', autoOffline: true },
  JSON.parse(localStorage.getItem('cfg') || '{}'));
if (!cfg.clientId) cfg.clientId = CLIENT_ID;
if (!cfg.equipo) cfg.equipo = 'movil-' + Math.random().toString(36).slice(2, 6);
const guardarCfg = () => localStorage.setItem('cfg', JSON.stringify(cfg));
guardarCfg();

// ------------------------------------------------------------------ IndexedDB
let _db;
function db() {
  if (_db) return _db;
  _db = new Promise((ok, mal) => {
    const r = indexedDB.open('biblioteca', 1);
    r.onupgradeneeded = () => { for (const s of ['pdfs', 'kv', 'entrantes']) if (!r.result.objectStoreNames.contains(s)) r.result.createObjectStore(s); };
    r.onsuccess = () => ok(r.result); r.onerror = () => mal(r.error);
  });
  return _db;
}
async function idb(store, modo, fn) {
  const d = await db();
  return new Promise((ok, mal) => {
    const tx = d.transaction(store, modo); const st = tx.objectStore(store);
    let res; const req = fn(st); if (req) req.onsuccess = () => (res = req.result);
    tx.oncomplete = () => ok(res); tx.onerror = () => mal(tx.error); tx.onabort = () => mal(tx.error);
  });
}
const kvGet = (k) => idb('kv', 'readonly', (s) => s.get(k));
const kvPut = (k, v) => idb('kv', 'readwrite', (s) => s.put(v, k));
const pdfGet = (id) => idb('pdfs', 'readonly', (s) => s.get(id));
const pdfPut = (id, blob) => idb('pdfs', 'readwrite', (s) => s.put(blob, id));
const pdfDel = (id) => idb('pdfs', 'readwrite', (s) => s.delete(id));
const pdfKeys = () => idb('pdfs', 'readonly', (s) => s.getAllKeys());

// ------------------------------------------------------------------ estado de la app
let datos = { items: [], carpetas: [], secciones: [] };
let porId = new Map();
let remotos = {};        // estados de todos los equipos (último sincronizado)
let mios = {};           // estados de este equipo
let sucios = new Set();  // ids cambiados que faltan por subir
let estados = {};        // combinación
let offline = new Set(); // ids guardados sin conexión
const ui = { tab: 'carpetas', ruta: [], texto: '', orden: 'recientes', limite: POR_PAGINA };

function combinar() {
  estados = { ...remotos };
  for (const [k, v] of Object.entries(mios)) if (!estados[k] || (v.t || 0) >= (estados[k].t || 0)) estados[k] = v;
}
const sinAcentos = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const ultima = (r) => String(r).split('/').pop().replace(/^0\d /, '');
function aviso(t, ms = 3200) { const a = $('#aviso'); a.textContent = t; a.hidden = false; clearTimeout(aviso.t); aviso.t = setTimeout(() => (a.hidden = true), ms); }
function syncMsg(t) { const e = $('#estadoSync'); e.textContent = t || ''; e.hidden = !t; }
function prepararDatos(d) {
  datos = d; porId = new Map();
  for (const it of datos.items) { it._b = sinAcentos(`${it.titulo} ${it.autor} ${it.anio} ${it.carpeta}`); porId.set(it.id, it); }
}

// ------------------------------------------------------------------ autenticación Microsoft (OAuth 2 + PKCE)
const AUTH = 'https://login.microsoftonline.com/common/oauth2/v2.0';
const SCOPES = 'Files.ReadWrite offline_access User.Read';
const redirectUri = () => location.origin + location.pathname.replace(/index\.html$/, '');
const b64url = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
let tokens = JSON.parse(localStorage.getItem('tokens') || 'null');

async function entrar(prompt = 'select_account') {
  if (!cfg.clientId) { aviso('Primero escribe el ID de la aplicación en Configuración'); mostrarConfig(); return; }
  const verifier = b64url(crypto.getRandomValues(new Uint8Array(32)));
  const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  const state = b64url(crypto.getRandomValues(new Uint8Array(12)));
  localStorage.setItem('pkce', JSON.stringify({ verifier, state }));
  const p = new URLSearchParams({ client_id: cfg.clientId, response_type: 'code', redirect_uri: redirectUri(), response_mode: 'query',
    scope: SCOPES, code_challenge: challenge, code_challenge_method: 'S256', state, prompt });
  location.assign(`${AUTH}/authorize?${p}`);
}
async function pedirToken(params) {
  const r = await fetch(`${AUTH}/token`, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: cfg.clientId, scope: SCOPES, ...params }) });
  const j = await r.json();
  if (!r.ok) throw new Error(j.error_description?.split('\r\n')[0] || j.error || 'error de inicio de sesión');
  tokens = { access: j.access_token, refresh: j.refresh_token || tokens?.refresh, exp: Date.now() + (j.expires_in - 90) * 1000 };
  localStorage.setItem('tokens', JSON.stringify(tokens));
  return tokens.access;
}
async function regresoDeMicrosoft() {
  const q = new URLSearchParams(location.search);
  if (!q.has('code') && !q.has('error')) return;
  history.replaceState(null, '', redirectUri());
  if (q.has('error')) { $('#msgInicio').textContent = 'No se pudo entrar: ' + (q.get('error_description') || q.get('error')); return; }
  const pk = JSON.parse(localStorage.getItem('pkce') || '{}'); localStorage.removeItem('pkce');
  if (pk.state !== q.get('state')) { $('#msgInicio').textContent = 'El inicio de sesión expiró; inténtalo de nuevo.'; return; }
  try { await pedirToken({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: redirectUri(), code_verifier: pk.verifier }); }
  catch (e) { $('#msgInicio').textContent = 'No se pudo entrar: ' + e.message; }
}
async function token() {
  if (!tokens) return null;
  if (Date.now() < tokens.exp) return tokens.access;
  if (!tokens.refresh) return null;
  try { return await pedirToken({ grant_type: 'refresh_token', refresh_token: tokens.refresh }); }
  catch (e) { if (navigator.onLine) { tokens = null; localStorage.removeItem('tokens'); } throw e; }
}
function salir() { tokens = null; localStorage.removeItem('tokens'); location.assign(redirectUri()); }

// ------------------------------------------------------------------ acceso a los datos (OneDrive o PC)
const ruta = (rel) => '/me/drive/root:/' + `${cfg.ruta}/${rel}`.split('/').filter(Boolean).map(encodeURIComponent).join('/');
async function graph(path, opts = {}, reintento = true) {
  const t = await token();
  if (!t) throw Object.assign(new Error('Tu sesión terminó: vuelve a entrar'), { sesion: true });
  const r = await fetch('https://graph.microsoft.com/v1.0' + path, { ...opts, headers: { Authorization: 'Bearer ' + t, ...(opts.headers || {}) } });
  if (r.status === 401 && reintento) { tokens.exp = 0; return graph(path, opts, false); }
  if (!r.ok) {
    const j = await r.json().catch(() => ({}));
    throw Object.assign(new Error(r.status === 404 ? 'no encontrado' : (j.error?.message || r.statusText)), { status: r.status });
  }
  return r;
}
async function descargar(rel) {
  const it = await (await graph(ruta(rel))).json();
  const r = await fetch(it['@microsoft.graph.downloadUrl']);
  if (!r.ok) throw new Error('no se pudo descargar');
  return r;
}
async function local(path, opts = {}) {
  const r = await fetch(path, { ...opts, headers: { 'X-Token': window.TOKEN, ...(opts.headers || {}) } });
  if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || r.statusText);
  return r;
}

const fuente = {
  async biblioteca() {
    if (LOCAL) { const d = await (await local('/api/biblioteca')).json(); const e = d.estados; delete d.estados; return [d, e]; }
    let d;
    try { d = await (await descargar('_Herramienta/biblioteca.json')).json(); }
    catch (e) { if (e.status === 404) throw new Error(`No encontré «${cfg.ruta}/_Herramienta/biblioteca.json» en tu OneDrive. Revisa la carpeta en Configuración.`); throw e; }
    const e = {};
    try {
      const lista = await (await graph(ruta('_Herramienta/estado') + ':/children?$top=200')).json();
      await Promise.all(lista.value.filter((f) => f.name.endsWith('.json')).map(async (f) => {
        const j = await (await fetch(f['@microsoft.graph.downloadUrl'])).json().catch(() => ({}));
        for (const [k, v] of Object.entries(j)) if (v && (!e[k] || (v.t || 0) > (e[k].t || 0))) e[k] = v;
      }));
    } catch (err) { if (err.status !== 404) throw err; }
    return [d, e];
  },
  async pdf(it) {
    if (LOCAL) return (await local(`/pdf?id=${encodeURIComponent(it.id)}&k=${encodeURIComponent(window.TOKEN)}`)).blob();
    return (await descargar(it.ruta)).blob();
  },
  async subirEstados() {
    if (LOCAL) {
      for (const id of [...sucios]) await local('/api/estado', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ id, ...mios[id] }) });
      return;
    }
    await graph(ruta(`_Herramienta/estado/${cfg.equipo}.json`) + ':/content', { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(mios) });
  },
  async subirArchivo(f, progreso) {
    if (LOCAL) {
      await local('/api/subir', { method: 'POST', body: f, headers: { 'X-Nombre': encodeURIComponent(f.name), 'Content-Type': 'application/octet-stream' } });
      return;
    }
    const nombre = f.name.replace(/[<>:"/\\|?*]/g, '-');
    const ses = await (await graph(ruta('00 Nuevos/' + nombre) + ':/createUploadSession', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } }) })).json();
    const TROZO = 320 * 1024 * 16;
    for (let i = 0; i < f.size; i += TROZO) {
      const fin = Math.min(i + TROZO, f.size);
      const r = await fetch(ses.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${i}-${fin - 1}/${f.size}` }, body: f.slice(i, fin) });
      if (!r.ok && r.status !== 202) throw new Error('falló la subida de ' + f.name);
      progreso?.(fin / f.size);
    }
  },
  async alTerminarSubida() { if (LOCAL) await local('/api/organizar', { method: 'POST' }); },
};

// ------------------------------------------------------------------ sincronización
let sincronizando = false;
let ultimaSync = null;
async function sincronizar(silencioso = false) {
  if (sincronizando || !navigator.onLine) { if (!navigator.onLine && !silencioso) aviso('Sin conexión: usas la copia guardada'); return; }
  sincronizando = true;
  try {
    if (!silencioso) syncMsg('Sincronizando con OneDrive…');
    if (sucios.size) await subirCambios();
    const [d, e] = await fuente.biblioteca();
    prepararDatos(d); remotos = e;
    ultimaSync = Date.now();
    await kvPut('biblioteca', d); await kvPut('remotos', e); await kvPut('ultimaSync', ultimaSync);
    combinar(); dibujar();
    syncMsg('');
    await recibirCompartidos();
    if (cfg.autoOffline) guardarPendientesSinConexion();
  } catch (err) {
    syncMsg(err.sesion ? 'Tu sesión de Microsoft terminó. Ve a «Más» → Entrar.' : 'No se pudo sincronizar: ' + err.message);
  } finally { sincronizando = false; }
}
async function subirCambios() {
  try { await fuente.subirEstados(); sucios.clear(); await kvPut('sucios', []); }
  catch (e) { /* se reintenta en la siguiente sincronización */ }
}
let tSubir;
async function cambiarEstado(id, cambios) {
  const actual = { ...(estados[id] || {}) };
  Object.assign(actual, cambios, { t: Date.now() });
  mios[id] = actual; sucios.add(id); combinar();
  await kvPut('mios', mios); await kvPut('sucios', [...sucios]);
  clearTimeout(tSubir); tSubir = setTimeout(() => navigator.onLine && subirCambios(), 1500);
  if (cfg.autoOffline && (['por_leer', 'leyendo'].includes(actual.estado) || actual.fav)) guardarSinConexion(porId.get(id), true);
}
window.addEventListener('online', () => sincronizar(true));

// ------------------------------------------------------------------ sin conexión
const descargando = new Set();
async function guardarSinConexion(it, silencioso) {
  if (!it || offline.has(it.id) || descargando.has(it.id) || !navigator.onLine) return;
  descargando.add(it.id);
  try { const b = await fuente.pdf(it); await pdfPut(it.id, b); offline.add(it.id); if (!silencioso) aviso('Guardado para leer sin conexión'); }
  catch (e) { if (!silencioso) aviso('No se pudo guardar: ' + e.message); }
  finally { descargando.delete(it.id); }
}
async function guardarPendientesSinConexion() {
  const lista = datos.items.filter((it) => { const e = estados[it.id]; return e && (e.estado === 'por_leer' || e.estado === 'leyendo' || e.fav) && !offline.has(it.id); });
  for (const it of lista) await guardarSinConexion(it, true);
}
async function espacioUsado() {
  try { const e = await navigator.storage?.estimate(); return e ? (e.usage / 1048576).toFixed(0) + ' MB' : '?'; } catch { return '?'; }
}

// ------------------------------------------------------------------ PDF compartidos y subidas
async function recibirCompartidos() {
  const llaves = await idb('entrantes', 'readonly', (s) => s.getAllKeys());
  if (!llaves?.length) return;
  if (!navigator.onLine) { syncMsg(`${llaves.length} PDF recibido(s): se subirán a «00 Nuevos» cuando haya conexión`); return; }
  const arch = [];
  for (const k of llaves) { const v = await idb('entrantes', 'readonly', (s) => s.get(k)); arch.push([k, new File([v.blob], v.nombre, { type: 'application/pdf' })]); }
  await subir(arch.map((a) => a[1]), async (i) => idb('entrantes', 'readwrite', (s) => s.delete(arch[i][0])));
}
async function subir(archivos, alSubirUno) {
  archivos = [...archivos];
  if (!archivos.length) return;
  let ok = 0;
  for (let i = 0; i < archivos.length; i++) {
    const f = archivos[i];
    try {
      await fuente.subirArchivo(f, (p) => syncMsg(`Subiendo ${i + 1} de ${archivos.length}: ${f.name} (${Math.round(p * 100)}%)`));
      syncMsg(`Subiendo ${i + 1} de ${archivos.length}: ${f.name}`);
      ok++; await alSubirUno?.(i);
    } catch (e) { aviso(`No se pudo subir ${f.name}: ${e.message}`, 6000); }
  }
  try { await fuente.alTerminarSubida(); } catch { /* el organizador de la PC lo hará después */ }
  syncMsg('');
  aviso(LOCAL ? `${ok} PDF subidos y organizados` : `${ok} PDF enviados a «00 Nuevos». Tu PC los organizará (a las 9:00 o al abrir el gestor).`, 6000);
  if (LOCAL) sincronizar(true);
}

// ------------------------------------------------------------------ navegación (botón atrás de Android)
const pila = [];
function adelante(deshacer) { pila.push(deshacer); history.pushState({ n: pila.length }, ''); }
window.addEventListener('popstate', () => { const f = pila.pop(); if (f) f(); });
function atras() { if (pila.length) history.back(); }

// ------------------------------------------------------------------ dibujar listas
function enCarpeta(it, c) { return it.carpeta === c || it.carpeta.startsWith(c + '/') || (it.accesos || []).some((a) => a === c || a.startsWith(c + '/')); }
function ordenar(lista, porCambio) {
  if (porCambio) return lista.sort((a, b) => (estados[b.id]?.t || 0) - (estados[a.id]?.t || 0));
  const cmp = {
    recientes: (a, b) => b.agregado - a.agregado,
    anio: (a, b) => (parseInt(b.anio) || 0) - (parseInt(a.anio) || 0),
    autor: (a, b) => (a.autor || '~').localeCompare(b.autor || '~', 'es'),
    titulo: (a, b) => a.titulo.localeCompare(b.titulo, 'es', { numeric: true }),
  }[ui.orden];
  // carpetas sin autores (p. ej. Resúmenes JOYA, numerados): orden por título
  if (ui.orden === 'recientes' && lista.length && lista.every((it) => !it.autor)) return lista.sort((a, b) => a.titulo.localeCompare(b.titulo, 'es', { numeric: true }));
  return lista.sort(cmp);
}
function filaItem(it, mostrarCarpeta) {
  const e = estados[it.id] || {};
  const sub = [esc([it.autor, it.anio].filter(Boolean).join(' · '))].filter(Boolean);
  if (e.estado) sub.push(`<span class="etq ${e.estado}">${NOMBRE_ESTADO[e.estado]}</span>`);
  if (e.fav) sub.push('★');
  if (offline.has(it.id)) sub.push('<span title="Disponible sin conexión">⤓</span>');
  if (mostrarCarpeta) sub.push(`<span>${esc(ultima(it.carpeta))}</span>`);
  return `<div class="fila" data-id="${it.id}"><span class="punto ${e.estado || ''}"></span>
    <div class="txt"><div class="nom">${esc(it.titulo)}</div><div class="sub">${sub.join(' ')}</div></div>
    <button class="mas" data-menu="${it.id}" aria-label="Opciones">⋮</button></div>`;
}
function listaItems(lista, mostrarCarpeta) {
  if (!lista.length) return '<p class="vacio">No hay artículos aquí.</p>';
  return `<div class="grupo">${lista.slice(0, ui.limite).map((it) => filaItem(it, mostrarCarpeta)).join('')}</div>` +
    (lista.length > ui.limite ? `<button class="secundario mas-items" data-accion="mas">Mostrar más (${lista.length - ui.limite})</button>` : '');
}
function chipsOrden() {
  return `<div class="orden">${[['recientes', 'Recientes'], ['anio', 'Año'], ['autor', 'Autor'], ['titulo', 'Título']]
    .map(([k, t]) => `<button data-orden="${k}" class="${ui.orden === k ? 'on' : ''}">${t}</button>`).join('')}</div>`;
}

function dibujar() {
  const c = $('#contenido');
  $('#btnAtras').hidden = !(ui.tab === 'carpetas' && ui.ruta.length);
  document.querySelectorAll('.pestanas button').forEach((b) => b.classList.toggle('activa', b.dataset.tab === ui.tab));
  if (ui.texto) {
    const pal = sinAcentos(ui.texto).split(/\s+/).filter(Boolean);
    const r = ordenar(datos.items.filter((it) => pal.every((p) => it._b.includes(p))));
    $('#titulo').textContent = `Buscar (${r.length})`;
    c.innerHTML = chipsOrden() + listaItems(r, true); return;
  }
  if (ui.tab === 'carpetas') return dibujarCarpetas(c);
  if (ui.tab === 'mas') return dibujarMas(c);
  const filtro = ui.tab === 'fav' ? (e) => e?.fav : (e) => e?.estado === ui.tab;
  const r = ordenar(datos.items.filter((it) => filtro(estados[it.id])), true);
  $('#titulo').textContent = { por_leer: 'Por leer', leyendo: 'Leyendo', fav: 'Favoritos', leido: 'Leídos' }[ui.tab];
  c.innerHTML = r.length ? listaItems(r, true) : `<p class="vacio">${{ por_leer: 'Marca artículos como «Por leer» con el botón ⋮ y aparecerán aquí, guardados para leer sin conexión.', leyendo: 'Los artículos que abras aparecerán aquí.', fav: 'Marca favoritos con ★ desde el botón ⋮.', leido: 'Aún no marcas artículos como leídos.' }[ui.tab]}</p>`;
}
function dibujarCarpetas(c) {
  const actual = ui.ruta.join('/');
  if (!actual) {
    $('#titulo').textContent = 'Biblioteca';
    const secs = (datos.secciones || []).filter((s) => datos.items.some((it) => it.seccion === s));
    const recientes = [...datos.items].sort((a, b) => b.agregado - a.agregado).slice(0, 8);
    const leyendo = datos.items.filter((it) => estados[it.id]?.estado === 'leyendo').sort((a, b) => (estados[b.id]?.t || 0) - (estados[a.id]?.t || 0)).slice(0, 3);
    c.innerHTML = (leyendo.length ? `<div class="grupo-tit">Continuar leyendo</div><div class="grupo">${leyendo.map((it) => filaItem(it, true)).join('')}</div>` : '') +
      `<div class="grupo-tit">Secciones</div><div class="grupo">${secs.map((s) => `<div class="fila" data-carpeta="${esc(s)}"><span class="ic">${s.startsWith('Libros') ? '📚' : s.startsWith('Res') ? '💎' : '📁'}</span><div class="txt"><div class="nom">${esc(s.replace(/^0\d /, ''))}</div></div><span class="n">${datos.items.filter((it) => enCarpeta(it, s)).length}</span><span class="chev">›</span></div>`).join('')}</div>` +
      `<div class="grupo-tit">Agregados recientemente</div><div class="grupo">${recientes.map((it) => filaItem(it, true)).join('')}</div>` +
      (datos.por_revisar ? `<p class="vacio">${datos.por_revisar} archivo(s) esperan revisión en la PC («Por revisar»).</p>` : '');
    return;
  }
  $('#titulo').textContent = ultima(actual);
  const hijos = [...new Set(datos.carpetas.filter((k) => k.startsWith(actual + '/')).map((k) => actual + '/' + k.slice(actual.length + 1).split('/')[0]))].sort((a, b) => a.localeCompare(b, 'es'));
  const directos = ordenar(datos.items.filter((it) => it.carpeta === actual || (it.accesos || []).includes(actual)));
  c.innerHTML = (hijos.length ? `<div class="grupo">${hijos.map((h) => `<div class="fila" data-carpeta="${esc(h)}"><span class="ic">📁</span><div class="txt"><div class="nom">${esc(ultima(h))}</div></div><span class="n">${datos.items.filter((it) => enCarpeta(it, h)).length}</span><span class="chev">›</span></div>`).join('')}</div>` : '') +
    (directos.length ? chipsOrden() + listaItems(directos, false) : (hijos.length ? '' : '<p class="vacio">Carpeta vacía.</p>'));
}
async function dibujarMas(c) {
  $('#titulo').textContent = 'Más';
  const ult = ultimaSync;
  const nLeidos = datos.items.filter((it) => estados[it.id]?.estado === 'leido').length;
  c.innerHTML = `
    <div class="grupo-tit">Biblioteca</div>
    <div class="grupo">
      <div class="fila" data-accion="leidos"><span class="ic">✓</span><div class="txt"><div class="nom">Leídos</div></div><span class="n">${nLeidos}</span><span class="chev">›</span></div>
      <div class="fila" data-accion="subir"><span class="ic">⤴</span><div class="txt"><div class="nom">Subir PDF a «00 Nuevos»</div><div class="sub">Desde el celular. También puedes compartir un PDF desde WhatsApp → «Biblioteca».</div></div></div>
      <div class="fila" data-accion="sync"><span class="ic">⟳</span><div class="txt"><div class="nom">Sincronizar ahora</div><div class="sub">${ult ? 'Última: ' + new Date(ult).toLocaleString('es-MX') : 'Nunca'} · ${datos.items.length} artículos</div></div></div>
    </div>
    <div class="grupo-tit">Sin conexión</div>
    <div class="grupo">
      <div class="fila"><span class="ic">⤓</span><div class="txt"><div class="nom">${offline.size} PDF guardados en este equipo</div><div class="sub">Espacio usado: <span id="espacio">…</span></div></div></div>
      <div class="fila" data-accion="liberar"><span class="ic">🗑</span><div class="txt"><div class="nom">Liberar espacio</div><div class="sub">Quita del equipo los PDF ya leídos que no son favoritos</div></div></div>
    </div>
    <div class="grupo-tit">Cuenta y configuración</div>
    <div class="grupo">
      ${LOCAL ? '<div class="fila"><span class="ic">💻</span><div class="txt"><div class="nom">Modo de prueba: conectada al gestor de la PC</div></div></div>'
      : tokens ? '<div class="fila" data-accion="salir"><span class="ic">⎋</span><div class="txt"><div class="nom">Cerrar sesión de Microsoft</div></div></div>'
        : '<div class="fila" data-accion="entrar"><span class="ic">→</span><div class="txt"><div class="nom">Entrar con mi cuenta Microsoft</div></div></div>'}
      <div class="fila" data-accion="config"><span class="ic">⚙</span><div class="txt"><div class="nom">Configuración</div><div class="sub">Carpeta, nombre del equipo, descargas automáticas</div></div><span class="chev">›</span></div>
    </div>`;
  $('#espacio').textContent = await espacioUsado();
}

function mostrarConfig() {
  const enInicio = !$('#pInicio').hidden;
  const c = enInicio ? $('#pInicio .inicio') : $('#contenido');
  if (!enInicio) { $('#titulo').textContent = 'Configuración'; adelante(() => dibujar()); }
  c.innerHTML = `<form class="form" id="fConfig">
    ${LOCAL ? '' : `<label>ID de la aplicación (Application / client ID de Microsoft)<input name="clientId" value="${esc(cfg.clientId)}" placeholder="00000000-0000-0000-0000-000000000000" autocomplete="off"></label>
    <p class="sutil">Dirección de retorno que debes registrar en Microsoft (tipo «Aplicación de página única / SPA»):<br><code>${esc(redirectUri())}</code></p>`}
    <label>Carpeta de la biblioteca dentro de OneDrive<input name="ruta" value="${esc(cfg.ruta)}"></label>
    <label>Nombre de este equipo (para los estados de lectura)<input name="equipo" value="${esc(cfg.equipo)}"></label>
    <label class="check"><input type="checkbox" name="autoOffline" ${cfg.autoOffline ? 'checked' : ''}> Guardar sin conexión, automáticamente, lo que marque «Por leer», «Leyendo» o ★</label>
    <button class="primario" type="submit">Guardar</button>
  </form>`;
  $('#fConfig').addEventListener('submit', (ev) => {
    ev.preventDefault(); const f = new FormData(ev.target);
    if (!LOCAL) cfg.clientId = String(f.get('clientId') || '').trim();
    cfg.ruta = String(f.get('ruta') || '').trim().replace(/^\/+|\/+$/g, '') || cfg.ruta;
    cfg.equipo = String(f.get('equipo') || '').trim().replace(/[^A-Za-z0-9_-]/g, '-') || cfg.equipo;
    cfg.autoOffline = !!f.get('autoOffline'); guardarCfg();
    aviso('Configuración guardada');
    if (enInicio) location.reload(); else { atras(); sincronizar(); }
  });
}

// ------------------------------------------------------------------ hoja de opciones
function abrirHoja(html, alClic) {
  const h = $('#hoja'); h.innerHTML = html; h.hidden = false; $('#velo').hidden = false;
  h.onclick = async (ev) => { const b = ev.target.closest('button.op'); if (!b) return; cerrarHoja(true); await alClic(b.dataset.op); };
  adelante(() => cerrarHoja(false));
}
function cerrarHoja(conHistorial) { if ($('#hoja').hidden) return; $('#hoja').hidden = true; $('#velo').hidden = true; if (conHistorial) atras(); }
$('#velo').addEventListener('click', () => cerrarHoja(true));

function menuItem(id, enLector) {
  const it = porId.get(id); if (!it) return;
  const e = estados[id] || {};
  abrirHoja(`<h3>${esc(it.titulo)}</h3><p class="sutil">${esc([it.autor, it.anio].filter(Boolean).join(' · '))} — ${esc(it.carpeta.replace(/^0\d /, ''))}</p>
    ${ESTADOS.map(([k, t, ic]) => `<button class="op ${e.estado === k ? 'on' : ''}" data-op="${k}"><span class="ic">${ic}</span>${t}${e.estado === k ? ' ✓' : ''}</button>`).join('')}
    ${e.estado ? '<button class="op" data-op="quitar"><span class="ic">○</span>Quitar marca</button>' : ''}
    <button class="op" data-op="fav"><span class="ic">${e.fav ? '★' : '☆'}</span>${e.fav ? 'Quitar de favoritos' : 'Favorito'}</button><hr>
    ${offline.has(id) ? '<button class="op" data-op="borrar"><span class="ic">🗑</span>Quitar del equipo (sin conexión)</button>' : '<button class="op" data-op="guardar"><span class="ic">⤓</span>Guardar sin conexión</button>'}
    <button class="op" data-op="compartir"><span class="ic">⇪</span>Abrir en otra app / compartir</button>
    ${!enLector ? `<button class="op" data-op="carpeta"><span class="ic">📁</span>Ir a la carpeta</button>` : ''}`, async (op) => {
    if (ESTADOS.some(([k]) => k === op)) await cambiarEstado(id, { estado: op });
    else if (op === 'quitar') await cambiarEstado(id, { estado: '' });
    else if (op === 'fav') await cambiarEstado(id, { fav: !e.fav });
    else if (op === 'guardar') await guardarSinConexion(it);
    else if (op === 'borrar') { await pdfDel(id); offline.delete(id); aviso('Quitado del equipo'); }
    else if (op === 'compartir') await compartir(it);
    else if (op === 'carpeta') { ui.tab = 'carpetas'; ui.texto = ''; $('#buscar').value = ''; $('#cajaBuscar').hidden = true; ui.ruta = it.carpeta.split('/'); }
    if (!enLector) dibujar();
  });
}
async function obtenerPdf(it) {
  let b = await pdfGet(it.id);
  if (b) return b;
  if (!navigator.onLine) throw new Error('Sin conexión y este PDF no está guardado en el equipo');
  b = await fuente.pdf(it);
  try { await pdfPut(it.id, b); offline.add(it.id); } catch { /* sin espacio: se lee igual */ }
  return b;
}
async function compartir(it) {
  try {
    const b = await obtenerPdf(it);
    const nombre = it.ruta.split('/').pop();
    const f = new File([b], nombre, { type: it.tipo === 'pdf' ? 'application/pdf' : 'multipart/related' });
    if (navigator.canShare?.({ files: [f] })) await navigator.share({ files: [f], title: it.titulo });
    else { const a = document.createElement('a'); a.href = URL.createObjectURL(f); a.download = nombre; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 60000); }
  } catch (e) { if (e.name !== 'AbortError') aviso('No se pudo: ' + e.message); }
}

// ------------------------------------------------------------------ lector de PDF (pdf.js)
const lector = { doc: null, it: null, zoom: 1, obs: null, pagina: 1, render: new Map() };
async function abrirLector(id) {
  const it = porId.get(id); if (!it) return;
  if (it.tipo !== 'pdf') { aviso('Es una página web guardada: se abrirá en otra app'); return compartir(it); }
  lector.it = it; lector.zoom = 1;
  $('#lTitulo').textContent = it.titulo; $('#lPagina').textContent = '';
  $('#lPaginas').innerHTML = ''; $('#lCargando').hidden = false; $('#lCargando').textContent = 'Cargando…';
  $('#pLector').hidden = false;
  adelante(cerrarLector);
  const e = estados[id] || {};
  if (!e.estado || e.estado === 'por_leer') cambiarEstado(id, { estado: 'leyendo' });
  try {
    if (!window.pdfjsLib) throw new Error('el visor de PDF no cargó; abre la app una vez con conexión');
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    const blob = await obtenerPdf(it);
    if (lector.it !== it) return;
    lector.doc = await pdfjsLib.getDocument({ data: new Uint8Array(await blob.arrayBuffer()) }).promise;
    await armarPaginas(e.pagina || 1);
  } catch (err) {
    $('#lCargando').textContent = 'No se pudo abrir: ' + err.message;
  }
}
async function armarPaginas(irA) {
  const cont = $('#lPaginas'); const doc = lector.doc;
  const p1 = await doc.getPage(1); const v1 = p1.getViewport({ scale: 1 });
  const ancho = Math.min(cont.clientWidth - 12, 1100) * lector.zoom;
  cont.innerHTML = '';
  lector.obs?.disconnect(); lector.render.clear();
  for (let i = 1; i <= doc.numPages; i++) {
    const d = document.createElement('div'); d.className = 'pagina'; d.dataset.n = i;
    d.style.width = ancho + 'px'; d.style.height = (ancho * v1.height / v1.width) + 'px';
    cont.appendChild(d);
  }
  lector.obs = new IntersectionObserver((ents) => {
    for (const en of ents) {
      const n = +en.target.dataset.n;
      if (en.isIntersecting) dibujarPagina(en.target, n, ancho);
      else if (lector.render.has(n)) { en.target.innerHTML = ''; lector.render.delete(n); }
    }
  }, { root: cont, rootMargin: '1200px 0px' });
  cont.querySelectorAll('.pagina').forEach((d) => lector.obs.observe(d));
  $('#lCargando').hidden = true;
  const destino = cont.querySelector(`.pagina[data-n="${Math.min(irA, doc.numPages)}"]`);
  if (destino && irA > 1) cont.scrollTop = destino.offsetTop - 8;
  actualizarPagina();
}
async function dibujarPagina(div, n, ancho) {
  if (lector.render.has(n)) return;
  lector.render.set(n, true);
  const page = await lector.doc.getPage(n);
  const v = page.getViewport({ scale: 1 });
  const escala = ancho / v.width; const dpr = Math.min(window.devicePixelRatio || 1, 2.5);
  const vp = page.getViewport({ scale: escala * dpr });
  div.style.height = (v.height * escala) + 'px';
  const cv = document.createElement('canvas'); cv.width = vp.width; cv.height = vp.height;
  try { await page.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise; } catch { lector.render.delete(n); return; }
  if (lector.render.has(n)) { div.innerHTML = ''; div.appendChild(cv); }
}
function actualizarPagina() {
  const cont = $('#lPaginas'); if (!lector.doc) return;
  const medio = cont.scrollTop + cont.clientHeight / 3;
  let n = 1;
  for (const d of cont.children) { if (d.offsetTop <= medio) n = +d.dataset.n; else break; }
  lector.pagina = n;
  $('#lPagina').textContent = `Página ${n} de ${lector.doc.numPages}`;
}
let tScroll;
$('#lPaginas').addEventListener('scroll', () => { clearTimeout(tScroll); tScroll = setTimeout(actualizarPagina, 120); });
function cerrarLector() {
  if (lector.it && lector.doc) {
    const id = lector.it.id; const e = estados[id] || {};
    if (e.pagina !== lector.pagina) cambiarEstado(id, { pagina: lector.pagina });
  }
  lector.obs?.disconnect(); lector.doc?.destroy(); lector.doc = null; lector.it = null;
  $('#lPaginas').innerHTML = ''; $('#pLector').hidden = true; dibujar();
}
$('#lCerrar').addEventListener('click', atras);
$('#lMas').addEventListener('click', () => { if (!lector.doc) return; const p = lector.pagina; lector.zoom = Math.min(lector.zoom * 1.25, 4); armarPaginas(p); });
$('#lMenos').addEventListener('click', () => { if (!lector.doc) return; const p = lector.pagina; lector.zoom = Math.max(lector.zoom / 1.25, 0.5); armarPaginas(p); });
$('#lOpciones').addEventListener('click', () => lector.it && menuItem(lector.it.id, true));
window.addEventListener('resize', () => { if (lector.doc) { clearTimeout(tScroll); const p = lector.pagina; tScroll = setTimeout(() => armarPaginas(p), 250); } });

// ------------------------------------------------------------------ eventos de la app
$('#contenido').addEventListener('click', async (ev) => {
  const menu = ev.target.closest('[data-menu]'); if (menu) return menuItem(menu.dataset.menu);
  const orden = ev.target.closest('[data-orden]'); if (orden) { ui.orden = orden.dataset.orden; return dibujar(); }
  const acc = ev.target.closest('[data-accion]');
  if (acc) {
    const a = acc.dataset.accion;
    if (a === 'mas') { ui.limite += POR_PAGINA; dibujar(); }
    else if (a === 'leidos') { const prev = ui.tab; ui.tab = 'leido'; dibujar(); adelante(() => { ui.tab = prev; dibujar(); }); }
    else if (a === 'subir') $('#archivo').click();
    else if (a === 'sync') sincronizar();
    else if (a === 'entrar') entrar();
    else if (a === 'salir') salir();
    else if (a === 'config') mostrarConfig();
    else if (a === 'liberar') {
      let n = 0;
      for (const id of await pdfKeys()) { const e = estados[id]; if (!porId.has(id) || (e?.estado === 'leido' && !e.fav)) { await pdfDel(id); offline.delete(id); n++; } }
      aviso(`${n} PDF quitados del equipo`); dibujar();
    }
    return;
  }
  const car = ev.target.closest('[data-carpeta]');
  if (car) { ui.tab = 'carpetas'; ui.ruta = car.dataset.carpeta.split('/'); ui.limite = POR_PAGINA; dibujar(); $('#contenido').scrollTop = 0; adelante(() => { ui.ruta.pop(); dibujar(); }); return; }
  const fila = ev.target.closest('.fila[data-id]'); if (fila) abrirLector(fila.dataset.id);
});
$('#btnAtras').addEventListener('click', atras);
document.querySelector('.pestanas').addEventListener('click', (ev) => {
  const b = ev.target.closest('button'); if (!b) return;
  if (b.dataset.tab === ui.tab && ui.tab === 'carpetas') ui.ruta = [];
  ui.tab = b.dataset.tab; ui.limite = POR_PAGINA; ui.texto = ''; $('#buscar').value = ''; $('#cajaBuscar').hidden = true;
  pila.length = 0; dibujar(); $('#contenido').scrollTop = 0;
});
$('#btnBuscar').addEventListener('click', () => {
  const caja = $('#cajaBuscar'); caja.hidden = !caja.hidden;
  if (!caja.hidden) $('#buscar').focus(); else { ui.texto = ''; $('#buscar').value = ''; dibujar(); }
});
let tBuscar;
$('#buscar').addEventListener('input', (ev) => { clearTimeout(tBuscar); tBuscar = setTimeout(() => { ui.texto = ev.target.value.trim(); ui.limite = POR_PAGINA; dibujar(); }, 150); });
$('#archivo').addEventListener('change', (ev) => { subir(ev.target.files); ev.target.value = ''; });
$('#btnEntrar').addEventListener('click', () => entrar());
$('#btnConfigInicio').addEventListener('click', mostrarConfig);

// ------------------------------------------------------------------ inicio
(async function iniciar() {
  if ('serviceWorker' in navigator && !LOCAL) navigator.serviceWorker.register('sw.js').catch(() => {});
  if (!LOCAL) await regresoDeMicrosoft();
  const guardada = await kvGet('biblioteca');
  mios = (await kvGet('mios')) || {}; remotos = (await kvGet('remotos')) || {}; sucios = new Set((await kvGet('sucios')) || []);
  offline = new Set((await pdfKeys()) || []);
  ultimaSync = (await kvGet('ultimaSync')) || null;
  if (!LOCAL && !tokens && !guardada) { $('#pInicio').hidden = false; return; }
  $('#pApp').hidden = false;
  if (guardada) { prepararDatos(guardada); combinar(); dibujar(); }
  else $('#contenido').innerHTML = '<p class="vacio">Cargando tu biblioteca…</p>';
  await sincronizar(!!guardada);
  if (new URLSearchParams(location.search).has('compartido')) history.replaceState(null, '', redirectUri());
  document.addEventListener('visibilitychange', () => { if (!document.hidden) sincronizar(true); });
})();
