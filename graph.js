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
    if (t.carpetaReusar && !t.carpetaReusada) {
      // v17: la carpeta vacía que dio el número se mueve/renombra al lugar del trabajo y se limpian sus plantillas en blanco
      const cr = t.carpetaReusar;
      try {
        progreso('Acomodando la carpeta ' + t.codigo + '…');
        await api('PATCH', `/drives/${r.driveId}/items/${cr.id}?@microsoft.graph.conflictBehavior=fail`, { name: trab, parentReference: { id: idCli } });
        for (const b of cr.basura || []) { try { await api('DELETE', `/drives/${r.driveId}/items/${b}`); } catch (_) {} }
      } catch (e) { console.warn('carpeta reutilizada', e); }
      t.carpetaReusada = true;
    }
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
  // v16: números libres para reutilizar. La oficina deja un archivo C26-308.txt en Cosechadoras/_Números libres;
  // la app los usa primero (de menor a mayor) y borra el archivo al tomarlo. Si la carpeta no existe, no hay libres.
  const CARPETA_LIBRES = '_Números libres';
  async function listarLibres(pre, busqueda) {
    try {
      const r = await carpetaRaiz();
      const j = await api('GET', `/drives/${r.driveId}/items/${r.id}:/${enc(CARPETA_LIBRES)}:/children?$select=name,id&$top=999`);
      const re = new RegExp('^' + pre + '-(\\d{3})\\.txt$', 'i');
      // Por seguridad: si ya hay una carpeta o archivo de trabajo con ese número ("C26-308 …"), no se reutiliza
      const enUso = n => busqueda.some(b => b.startsWith(`${pre}-${n} `));
      return j.value.map(x => ({ id: x.id, n: (re.exec(x.name) || [])[1] })).filter(x => x.n && !enUso(x.n)).sort((a, b) => a.n - b.n);
    } catch (e) { if (e.status !== 404) console.warn('números libres', e); return []; }
  }
  async function proximoId(t, extra) {
    const pre = prefijoDe(t), u = await ultimoId(pre, extra), lib = await listarLibres(pre, u.busqueda);
    return pre + '-' + (lib.length ? lib[0].n : pad(u.max + 1));
  }
  async function reservar(nombre, t, conflicto = 'fail') {
    const r = await carpetaRaiz(), pid = await carpetaIds();
    const datos = { uid: t.uid, tecnico: t.tecnico || '', cuenta: (cuenta() || {}).username || '', cliente: t.cliente_carpeta || '', maquina: [t.marca, t.modelo].filter(Boolean).join(' '), fecha: t.fecha || '', asignado: new Date().toISOString() };
    const blob = new Blob([JSON.stringify(datos, null, 1)], { type: 'text/plain' });
    try {
      await api('PUT', `/drives/${r.driveId}/items/${pid}:/${enc(nombre + '.txt')}:/content?@microsoft.graph.conflictBehavior=${conflicto}`, blob, { 'Content-Type': 'text/plain' });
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
  // v17: carpetas C26 de los últimos 30 números que quedaron vacías (creadas en la oficina y nunca usadas).
  // Las de otro cliente sólo si tienen más de 3 días.
  // "Vacía" = sin reserva de la app, sin fotos ni informe, y sólo con las plantillas en blanco
  // (km.docx, Datos informe, planilla) sin tocar desde que se creó la carpeta.
  const PLANTILLA = /^(km\.docx|datos informe[^/]*\.xlsx|[^/]*planilla[^/]*\.xlsx|leeme\.txt)$/i;
  let rutaRaiz;
  async function rutaDeRaiz() {
    if (rutaRaiz) return rutaRaiz;
    const r = await carpetaRaiz();
    const it = await api('GET', `/drives/${r.driveId}/items/${r.id}?$select=name,parentReference`);
    return (rutaRaiz = decodeURIComponent(it.parentReference.path || '') + '/' + it.name);
  }
  async function hijos(id) {
    const r = await carpetaRaiz(); let url = `/drives/${r.driveId}/items/${id}/children?$select=id,name,size,file,folder,createdDateTime,lastModifiedDateTime&$top=200`; const out = [];
    while (url) { const j = await api('GET', url); out.push(...j.value); url = j['@odata.nextLink']; }
    return out;
  }
  // Devuelve los archivos de plantilla a limpiar si la carpeta está vacía; null si tiene algo
  async function contenidoVacio(it) {
    const t0 = Date.parse(it.createdDateTime) || 0, sinTocar = x => (Date.parse(x.lastModifiedDateTime) || 0) - t0 < 30 * 60 * 1000;
    const basura = [];
    for (const h of await hijos(it.id)) {
      if (h.folder) {
        if (!/^fotos?\b/i.test(h.name)) return null;
        if (h.folder.childCount) { for (const n of await hijos(h.id)) { if (n.folder || !/^leeme\.txt$/i.test(n.name)) return null; } }
        basura.push(h);
      } else if (PLANTILLA.test(h.name) && sinTocar(h)) basura.push(h);
      else return null;
    }
    return basura;
  }
  async function carpetasVacias(t, pre, reservas, progreso) {
    try {
      const r = await carpetaRaiz(), raizP = await rutaDeRaiz(), cli = Meca.nombreCarpetaCliente(t);
      const conReserva = new Set(reservas.map(n => (new RegExp('^' + pre + '-(\\d{3})\\.txt$', 'i').exec(n) || [])[1]).filter(Boolean));
      const re = new RegExp('^' + pre + '-(\\d{3})(?![.\\d])(?!\\s+\\d)', 'i');
      const ctl = new AbortController(), to = setTimeout(() => ctl.abort(), 12000), tk = await token();
      let url = `${G}/drives/${r.driveId}/items/${r.id}/search(q='${pre}')?$select=id,name,folder,size,createdDateTime&$top=500`, vistos = [], vueltas = 0;
      while (url && vueltas++ < 6) {
        const resp = await fetch(url, { headers: { Authorization: 'Bearer ' + tk }, signal: ctl.signal });
        if (!resp.ok) break;
        const j = await resp.json(); vistos.push(...j.value); url = j['@odata.nextLink'];
      }
      clearTimeout(to);
      // Un número que aparece en más de una carpeta no se toca
      const cuenta = {}; vistos.forEach(x => { const m = re.exec(x.name); if (m) cuenta[m[1]] = (cuenta[m[1]] || 0) + 1; });
      const tope = vistos.reduce((mx, x) => { const m = re.exec(x.name); return m ? Math.max(mx, +m[1]) : mx; }, 0);
      const cand = vistos.filter(x => { const m = re.exec(x.name); return x.folder && m && +m[1] >= tope - 30 && !conReserva.has(m[1]) && cuenta[m[1]] === 1 && !(x.size > 2.5e6); });
      const out = [];
      for (const x of cand) {
        progreso('Revisando carpeta ' + x.name + '…');
        const it = await api('GET', `/drives/${r.driveId}/items/${x.id}?$select=id,name,createdDateTime,parentReference`);
        const ruta = decodeURIComponent(it.parentReference.path || '');
        if (!ruta.startsWith(raizP + '/')) continue;
        const rel = ruta.slice(raizP.length + 1).split('/');
        if (rel[0].startsWith('_')) continue;
        const mismo = rel[0] === cli, dias = (Date.now() - Date.parse(it.createdDateTime)) / 864e5;
        if (!mismo && !(dias > 3)) continue;
        const basura = await contenidoVacio(it);
        if (basura) out.push({ n: re.exec(it.name)[1], id: it.id, nombre: it.name, mismo, basura, ruta: rel.join('/') });
      }
      return out.sort((a, b) => (b.mismo - a.mismo) || (a.n - b.n));
    } catch (e) { console.warn('carpetas vacías', e); return []; }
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
    // Números ocupados. Contempla nombres con dos números ("C26-018.019", "C26-067 068")
    const usados = new Set();
    const reN = new RegExp('^' + pre + '-(\\d{1,3})((?:[. ]\\d{2,3}\\b)*)');
    [...u.reservas, ...u.busqueda].forEach(nm => { const m = reN.exec(nm); if (!m) return; const a = +m[1]; usados.add(a);
      (m[2].match(/\d+/g) || []).map(Number).forEach(b => { if (b > a && b <= a + 9) usados.add(b); }); });
    const vacias = await carpetasVacias(t, pre, u.reservas, progreso);
    const tomarVacia = async v => {
      const id = pre + '-' + v.n;
      progreso('Usando la carpeta vacía ' + id + '…');
      if (!(await reservar(id, t))) return null;
      t.carpetaReusar = { id: v.id, basura: v.basura.map(b => b.id), antes: v.ruta + '/' + v.nombre };
      return id;
    };
    for (const l of await listarLibres(pre, u.busqueda)) {
      const id = pre + '-' + l.n;
      progreso('Tomando el número libre ' + id + '…');
      // El que logra borrar el archivo se queda con el número; si otro técnico lo borró antes (404), se prueba el siguiente
      try { await api('DELETE', `/drives/${(await carpetaRaiz()).driveId}/items/${l.id}`); }
      catch (e) { if (e.status === 404) continue; console.warn('número libre', e); break; }
      if (await reservar(id, t, 'replace')) return id;
    }
    // v17: se revisan los últimos 30 números. El primero que esté sin usar (o con la carpeta vacía) se asigna.
    for (let k = Math.max(1, u.max - 30); k <= u.max; k++) {
      const v = vacias.find(x => +x.n === k);
      if (v) { const id = await tomarVacia(v); if (id) return id; continue; }
      if (usados.has(k)) continue;
      progreso('Tomando el número sin usar ' + pre + '-' + pad(k) + '…');
      if (await reservar(pre + '-' + pad(k), t)) return pre + '-' + pad(k);
    }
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
