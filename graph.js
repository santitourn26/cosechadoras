// Inicio de sesión Microsoft (MSAL) y subida a OneDrive con Microsoft Graph.
(function () {
  const C = window.MECATECH_CONFIG;
  const SCOPES = ['User.Read', 'Files.ReadWrite.All'];
  const G = 'https://graph.microsoft.com/v1.0';
  let pca, ready;
  const configurado = () => C.clientId && !C.clientId.startsWith('PEGAR') && C.tenantId && !C.tenantId.startsWith('PEGAR');

  function init() {
    if (ready) return ready;
    if (!configurado() || !window.msal) return (ready = Promise.resolve(null));
    pca = new msal.PublicClientApplication({
      auth: {
        clientId: C.clientId,
        authority: 'https://login.microsoftonline.com/' + C.tenantId,
        redirectUri: location.origin + location.pathname,
        navigateToLoginRequestUrl: false,
      },
      cache: { cacheLocation: 'localStorage' },
    });
    ready = pca.initialize()
      .then(() => pca.handleRedirectPromise())
      .then(r => { if (r && r.account) pca.setActiveAccount(r.account); return cuenta(); })
      .catch(e => { console.error(e); return null; });
    return ready;
  }
  function cuenta() {
    if (!pca) return null;
    const a = pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
    if (a) pca.setActiveAccount(a);
    return a;
  }
  function login() { return pca.loginRedirect({ scopes: SCOPES, prompt: 'select_account' }); }
  function logout() { return pca.logoutRedirect({ account: cuenta() }); }

  class NecesitaLogin extends Error {}
  async function token() {
    await init();
    const a = cuenta();
    if (!a) throw new NecesitaLogin('Iniciá sesión con tu cuenta @mecatech');
    try {
      return (await pca.acquireTokenSilent({ scopes: SCOPES, account: a })).accessToken;
    } catch (e) {
      // Sin señal no es un problema de sesión; cualquier otro fallo al renovar en silencio
      // (en iPhone suele ser un timeout del iframe) se resuelve iniciando sesión de nuevo.
      if (!navigator.onLine || /network|fetch/i.test(e.errorCode || '')) throw e;
      console.warn('token', e);
      throw new NecesitaLogin('La sesión de Microsoft venció: tocá "Iniciar sesión" para renovarla');
    }
  }
  async function api(method, url, body, headers = {}) {
    const tk = await token();
    const opt = { method, headers: { Authorization: 'Bearer ' + tk, ...headers } };
    if (body !== undefined) {
      if (body instanceof Blob) opt.body = body;
      else { opt.body = JSON.stringify(body); opt.headers['Content-Type'] = 'application/json'; }
    }
    const r = await fetch(url.startsWith('http') ? url : G + url, opt);
    if (!r.ok) {
      let msg = r.status + ' ' + r.statusText;
      try { const j = await r.json(); msg = (j.error && (j.error.code + ': ' + j.error.message)) || msg; } catch (_) {}
      const e = new Error(msg); e.status = r.status; throw e;
    }
    return r.status === 204 ? null : r.json();
  }
  const enc = s => encodeURIComponent(s).replace(/'/g, '%27');

  // Carpeta raíz "Cosechadoras": por vínculo compartido o por ruta en el OneDrive del dueño
  let raiz;
  async function carpetaRaiz() {
    if (raiz) return raiz;
    const intentos = [];
    if (C.enlaceCarpeta) {
      try {
        const b64 = btoa(unescape(encodeURIComponent(C.enlaceCarpeta.trim()))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
        const it = await api('GET', `/shares/u!${b64}/driveItem`, undefined, { Prefer: 'redeemSharingLink' });
        raiz = { driveId: it.parentReference.driveId, id: it.id, nombre: it.name };
        return raiz;
      } catch (e) { intentos.push('vínculo: ' + e.message); }
    }
    if (C.rutaCarpeta) {
      try {
        const it = await api('GET', '/me/drive/root:/' + C.rutaCarpeta.split('/').map(enc).join('/'));
        raiz = { driveId: it.parentReference.driveId, id: it.id, nombre: it.name };
        return raiz;
      } catch (e) { intentos.push('ruta: ' + e.message); }
    }
    throw new Error('No se encontró la carpeta Cosechadoras en OneDrive (' + intentos.join(' | ') + ')');
  }

  async function listarCarpetas(parentId) {
    const r = await carpetaRaiz();
    let url = `/drives/${r.driveId}/items/${parentId || r.id}/children?$select=name,id,folder&$top=999`;
    const out = [];
    while (url) {
      const j = await api('GET', url);
      j.value.filter(x => x.folder).forEach(x => out.push({ nombre: x.name, id: x.id }));
      url = j['@odata.nextLink'];
    }
    return out;
  }
  // Subcarpetas "de organización" de cada cliente (responsables, años…), hasta 2 niveles.
  // No incluye carpetas de trabajos (C26-…, 24-65…) ni de fotos.
  const esTrabajo = n => /^[A-Z]{1,3}\d{2}[-.]/i.test(n) || /^\d{2}-\d/.test(n) || /^fotos?\b/i.test(n);
  // IDs de trabajo vistos al recorrer carpetas (C26-123 …): sirven para saber el último número usado
  const idsVistos = {};
  const anotarIds = lista => lista.forEach(x => { const m = /^([A-Z])(\d{2})-(\d{1,3})\b/.exec(x.nombre); if (m) { const k = m[1] + m[2]; idsVistos[k] = Math.max(idsVistos[k] || 0, +m[3]); } });
  async function rutasDe(id) {
    const rutas = [];
    const t1 = await listarCarpetas(id); anotarIds(t1);
    const n1 = t1.filter(x => !esTrabajo(x.nombre));
    for (const a of n1) {
      rutas.push(a.nombre);
      const t2 = await listarCarpetas(a.id); anotarIds(t2);
      const n2 = t2.filter(x => !esTrabajo(x.nombre));
      for (const b of n2) { rutas.push(a.nombre + '/' + b.nombre); try { anotarIds(await listarCarpetas(b.id)); } catch (_) {} }
    }
    return rutas.sort((a, b) => a.localeCompare(b, 'es', { numeric: true }));
  }
  // Subcarpetas de UN cliente (rápido, al elegirlo). [] si no tiene; null si la carpeta todavía no existe.
  async function subcarpetasCliente(nombre) {
    const r = await carpetaRaiz();
    try {
      const it = await api('GET', `/drives/${r.driveId}/items/${r.id}:/${enc(nombre)}`);
      return await rutasDe(it.id);
    } catch (e) { if (e.status === 404) return null; throw e; }
  }
  // Todas (en segundo plano, para tenerlas sin señal). progreso(hechos, total)
  async function arbolClientes(progreso = () => {}) {
    const cli = (await listarCarpetas()).filter(x => !x.nombre.startsWith('_'));
    const out = {};
    let i = 0, hechos = 0;
    async function worker() {
      while (i < cli.length) {
        const c = cli[i++];
        try { out[c.nombre] = await rutasDe(c.id); } catch (e) { console.warn('subcarpetas', c.nombre, e); }
        progreso(++hechos, cli.length);
      }
    }
    await Promise.all([worker(), worker(), worker(), worker()]);
    return out;
  }

  const listarClientes = async () => (await listarCarpetas()).map(x => x.nombre).filter(n => !n.startsWith('_')).sort((a, b) => a.localeCompare(b, 'es'));

  // Crea la subcarpeta si no existe; devuelve su id
  async function carpeta(parentId, nombre) {
    const r = await carpetaRaiz();
    try {
      const it = await api('GET', `/drives/${r.driveId}/items/${parentId}:/${enc(nombre)}`);
      if (it.folder) return it.id;
    } catch (e) { if (e.status !== 404) throw e; }
    try {
      const it = await api('POST', `/drives/${r.driveId}/items/${parentId}/children`, { name: nombre, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' });
      return it.id;
    } catch (e) {
      if (e.status === 409) return (await api('GET', `/drives/${r.driveId}/items/${parentId}:/${enc(nombre)}`)).id;
      throw e;
    }
  }

  async function subir(parentId, nombre, blob) {
    const r = await carpetaRaiz();
    if (blob.size < 3.5 * 1024 * 1024) {
      return api('PUT', `/drives/${r.driveId}/items/${parentId}:/${enc(nombre)}:/content?@microsoft.graph.conflictBehavior=replace`, blob,
        { 'Content-Type': blob.type || 'application/octet-stream' });
    }
    const s = await api('POST', `/drives/${r.driveId}/items/${parentId}:/${enc(nombre)}:/createUploadSession`,
      { item: { '@microsoft.graph.conflictBehavior': 'replace' } });
    const CH = 320 * 1024 * 10; // 3,2 MB (múltiplo de 320 KiB)
    for (let i = 0; i < blob.size; i += CH) {
      const fin = Math.min(i + CH, blob.size);
      const resp = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${i}-${fin - 1}/${blob.size}` }, body: blob.slice(i, fin) });
      if (!resp.ok && resp.status !== 202) throw new Error('Subida cortada: ' + resp.status);
    }
  }

  // Sube el trabajo completo. progreso(texto). Devuelve la ruta final.
  async function subirTrabajo(t, archivos, progreso = () => {}) {
    const r = await carpetaRaiz();
    const cli = Meca.nombreCarpetaCliente(t);
    const trab = Meca.nombreCarpetaTrabajo(t);
    progreso('Carpeta del cliente…');
    let idCli = await carpeta(r.id, cli);
    for (const sub of Meca.subcarpetas(t)) { progreso('Carpeta ' + sub + '…'); idCli = await carpeta(idCli, sub); }
    const idTrab = await carpeta(idCli, trab);
    const ids = { '': idTrab };
    let i = 0;
    for (const a of archivos) {
      i++;
      const clave = a.ruta.join('/');
      if (!(clave in ids)) {
        let pid = idTrab;
        for (const sub of a.ruta) pid = await carpeta(pid, sub);
        ids[clave] = pid;
      }
      progreso(`Subiendo ${i}/${archivos.length}: ${a.nombre}`);
      await subir(ids[clave], a.nombre, a.blob);
    }
    return [r.nombre, cli, ...Meca.subcarpetas(t), trab].join('/');
  }

  // ---------- NUMERACIÓN DE TRABAJOS ----------
  // Cada ID se "reserva" creando un archivo C26-123.txt en Cosechadoras/_Numeración IDs (no tocar).
  // OneDrive no deja crear dos archivos con el mismo nombre (conflictBehavior=fail), así que dos
  // técnicos que envían al mismo tiempo nunca se llevan el mismo número.
  const CARPETA_IDS = '_Numeración IDs (no tocar)';
  const pad = n => String(n).padStart(3, '0');
  const prefijoDe = t => 'C' + String((t.fecha || '').slice(0, 4) || new Date().getFullYear()).slice(2);
  let idRes;
  async function carpetaIds() { if (idRes) return idRes; const r = await carpetaRaiz(); return (idRes = await carpeta(r.id, CARPETA_IDS)); }
  async function nombresEn(parentId) {
    const r = await carpetaRaiz(); let url = `/drives/${r.driveId}/items/${parentId}/children?$select=name&$top=999`; const out = [];
    while (url) { const j = await api('GET', url); j.value.forEach(x => out.push(x.name)); url = j['@odata.nextLink']; }
    return out;
  }
  const maxDe = (nombres, pre) => nombres.reduce((m, n) => { const x = new RegExp('^' + pre + '-(\\d{1,3})\\b').exec(n); return x ? Math.max(m, +x[1]) : m; }, 0);
  // Búsqueda en OneDrive (puede tardar en indexar carpetas muy nuevas: es un respaldo)
  async function buscarIds(pre) {
    try {
      const r = await carpetaRaiz();
      const ctl = new AbortController(); const to = setTimeout(() => ctl.abort(), 10000);
      const tk = await token();
      let url = `${G}/drives/${r.driveId}/items/${r.id}/search(q='${pre}')?$select=name&$top=500`, nombres = [], vueltas = 0;
      while (url && vueltas++ < 6) {
        const resp = await fetch(url, { headers: { Authorization: 'Bearer ' + tk }, signal: ctl.signal });
        if (!resp.ok) break;
        const j = await resp.json(); j.value.forEach(x => nombres.push(x.name)); url = j['@odata.nextLink'];
      }
      clearTimeout(to);
      return nombres;
    } catch (e) { console.warn('búsqueda de IDs', e); return []; }
  }
  // Último número usado: el mayor entre las reservas, lo que encontró la búsqueda y lo visto al recorrer carpetas
  async function ultimoId(pre, extra = 0) {
    const [res, bus] = await Promise.all([nombresEn(await carpetaIds()), buscarIds(pre)]);
    return { max: Math.max(maxDe(res, pre), maxDe(bus, pre), idsVistos[pre] || 0, extra || 0), reservas: res, busqueda: bus };
  }
  async function proximoId(t, extra) { const pre = prefijoDe(t); return pre + '-' + pad((await ultimoId(pre, extra)).max + 1); }
  async function reservar(nombre, t) {
    const r = await carpetaRaiz(), pid = await carpetaIds();
    const datos = { uid: t.uid, tecnico: t.tecnico || '', cuenta: (cuenta() || {}).username || '', cliente: t.cliente_carpeta || '', maquina: [t.marca, t.modelo].filter(Boolean).join(' '), fecha: t.fecha || '', asignado: new Date().toISOString() };
    const blob = new Blob([JSON.stringify(datos, null, 1)], { type: 'text/plain' });
    try {
      await api('PUT', `/drives/${r.driveId}/items/${pid}:/${enc(nombre + '.txt')}:/content?@microsoft.graph.conflictBehavior=fail`, blob, { 'Content-Type': 'text/plain' });
      return true;
    } catch (e) {
      if (e.status !== 409) throw e;
      // Ya existe: ¿es de este mismo trabajo (reintento)?
      try {
        const it = await api('GET', `/drives/${r.driveId}/items/${pid}:/${enc(nombre + '.txt')}?$select=id`);
        const tx = await (await fetch(`${G}/drives/${r.driveId}/items/${it.id}/content`, { headers: { Authorization: 'Bearer ' + (await token()) } })).text();
        if (JSON.parse(tx).uid === t.uid) return true;
      } catch (_) {}
      return false;
    }
  }
  // Asigna el ID al enviar. Automático: el siguiente libre. Manual (t.idAuto === false): verifica que nadie lo use.
  async function asignarId(t, extra, progreso = () => {}) {
    progreso('Buscando el último ID usado…');
    if (t.idAuto === false) {
      // ID cargado a mano (p. ej. carpeta ya creada desde la oficina): sólo se frena si otro trabajo de la app ya lo reservó
      if (!(await reservar(t.codigo, t))) throw new Error(`El ID ${t.codigo} ya lo tomó otro trabajo. Elegí "Asignar automáticamente" y volvé a enviar.`);
      return t.codigo;
    }
    const pre = prefijoDe(t);
    const u = await ultimoId(pre, extra);
    const usados = new Set([...u.reservas, ...u.busqueda].map(n => (new RegExp('^' + pre + '-(\\d{1,3})\\b').exec(n) || [])[1]).filter(Boolean).map(Number));
    let n = u.max + 1;
    for (let i = 0; i < 30; i++, n++) {
      if (usados.has(n)) continue;
      progreso('Reservando ' + pre + '-' + pad(n) + '…');
      if (await reservar(pre + '-' + pad(n), t)) return pre + '-' + pad(n);
    }
    throw new Error('No se pudo reservar un ID (demasiados choques). Probá de nuevo.');
  }

  window.MecaGraph = { init, configurado, cuenta, login, logout, listarClientes, arbolClientes, subcarpetasCliente, subirTrabajo, NecesitaLogin, carpetaRaiz, asignarId, proximoId, idsVistos };
})();
