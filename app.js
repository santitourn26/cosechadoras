// App de campo MECATECH - Cosechadoras
(function () {
  const $ = s => document.querySelector(s);
  const V = $('#vista');
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const toast = (m, ms = 2500) => { const t = $('#toast'); t.textContent = m; t.classList.add('on'); clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.remove('on'), ms); };
  const hoy = () => { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10); };
  const uid = () => (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));

  const CULTIVOS = ['Soja', 'Maíz', 'Girasol', 'Trigo', 'Cebada', 'Sorgo', 'Colza', 'Arveja', 'Maní', 'Avena', 'Camelina', 'Trébol blanco'];
  const CHICOS = ['Colza', 'Camelina', 'Trébol blanco'];   // cultivos de grano chico: permiten bandejas + aro
  const conBandejas = () => CHICOS.includes(actual.cultivo) && actual.metodo === 'bandejas';
  const MARCAS = ['John Deere', 'Case', 'New Holland', 'Claas', 'Massey Ferguson', 'Challenger', 'Fendt', 'Deutz', 'Vassalli', 'Don Roque', 'Metalfor', 'Bernardin', 'Gleaner', 'AGCO', 'Ideal'];
  const REG = [['vel', 'Vel. avance (km/h)'], ['rotor', 'RPM rotor'], ['concavo', 'Cóncavo (apertura)'], ['viento', 'RPM viento'], ['zar_sup', 'Zaranda sup'], ['zar_inf', 'Zaranda inf']];
  const PERD = [['cabezal', 'Pérd. cabezal (kg/ha)'], ['cola', 'Pérd. cola (kg/ha)'], ['precosecha', 'Precosecha (kg/ha)']];

  let actual = null;   // trabajo abierto
  let tab = 'trabajo';
  let clientes = [];
  let arbol = {};   // { 'Cosechadora Vireyes Agropecuaria': ['Nougues (Pehuajofe)', 'Nougues (Pehuajofe)/2026', …] }
  let cuenta = null;
  let subiendo = false;
  let sesionVencida = false;

  // ---------- estado de red / sesión ----------
  function pintarRed() {
    const p = $('#red');
    if (!navigator.onLine) { p.textContent = 'Sin señal'; p.className = 'pill off'; }
    else { p.textContent = cuenta ? (cuenta.name || cuenta.username).split(' ')[0] : 'En línea'; p.className = 'pill'; }
  }
  addEventListener('online', () => { pintarRed(); sincronizar(true); });
  addEventListener('offline', pintarRed);

  // ---------- guardado ----------
  let tGuardar;
  function guardarPronto() {
    clearTimeout(tGuardar);
    tGuardar = setTimeout(() => actual && Meca.store.put(actual), 400);
  }
  async function guardarYa() { clearTimeout(tGuardar); if (actual) await Meca.store.put(actual); }

  // ---------- LISTA ----------
  async function vistaLista() {
    await guardarYa();
    if (hayNueva) { location.reload(); return; }
    actual = null;
    $('#btnVolver').hidden = true; $('#subtitulo').textContent = 'Cosechadoras';
    const ts = (await Meca.store.all()).map(reparar).sort((a, b) => (b.modificado || '').localeCompare(a.modificado || ''));
    const pend = ts.filter(t => t.estado === 'listo').length;
    const cfg = MecaGraph.configurado();
    V.innerHTML = `
      <div class="card">
        ${!cfg ? `<p class="warn"><b>Falta configurar la conexión con OneDrive</b> (config.js). Mientras tanto podés cargar trabajos y exportarlos en ZIP.</p>` :
          cuenta ? `<div class="row"><div><div class="muted">Sesión</div><b>${esc(cuenta.name || '')}</b><div class="muted">${esc(cuenta.username)}</div></div>
              <button class="btn sec chico" id="btnSync" style="flex:none" ${pend ? '' : 'disabled'}>Enviar pendientes (${pend})</button></div>
              <div id="prog" class="progreso"></div>
              ${sesionVencida ? `<p class="err" style="margin:8px 0">La sesión de Microsoft venció. Iniciala de nuevo para enviar.</p>` : ''}
              <button class="btn ${sesionVencida ? '' : 'sec chico'} full" id="btnLogin" style="margin-top:8px" ${navigator.onLine ? '' : 'disabled'}>${sesionVencida ? 'Iniciar sesión con Microsoft' : 'Renovar sesión'}</button>`
          : `<p>Iniciá sesión con tu cuenta <b>@mecatech</b> una vez (con señal). Después podés trabajar sin conexión.</p>
             <button class="btn full" id="btnLogin" ${navigator.onLine ? '' : 'disabled'}>Iniciar sesión con Microsoft</button>`}
      </div>
      ${ts.length ? '' : '<p class="muted" style="text-align:center;margin:40px 0">Todavía no hay trabajos cargados en este teléfono.</p>'}
      ${ts.map(t => {
        const est = t.error && t.estado === 'listo' ? ['error', 'Error al enviar'] : t.estado === 'enviado' ? ['enviado', 'Enviado'] : t.estado === 'listo' ? ['listo', 'Pendiente de envío'] : ['borrador', 'Borrador'];
        return `<div class="card trabajo" data-uid="${t.uid}">
          <div class="info"><div class="t1">${esc(etiquetaId(t))} · ${esc(Meca.maquina(t) || 'Sin máquina')}</div>
          <div class="muted">${esc(Meca.sinPrefijo(Meca.nombreCarpetaCliente(t)) || 'Sin cliente')}${t.subcarpeta && t.subcarpeta.trim() ? ' › ' + esc(t.subcarpeta.trim().replace(/\//g, ' › ')) : ''} · ${esc(t.cultivo || '')} · ${(t.mediciones || []).length} med. · ${(t.fotos || []).length} fotos</div></div>
          <span class="estado ${est[0]}">${est[1]}</span>
          ${t.estado !== 'listo' ? `<button class="btn peligro chico" data-borrart="${t.uid}" aria-label="Borrar" title="Borrar">🗑</button>` : ''}</div>`;
      }).join('')}
      ${ts.filter(t => t.estado === 'borrador').length > 1 ? `<button class="btn sec chico" id="btnBorrarBorr" style="margin:0 auto 10px;display:flex">Borrar todos los borradores (${ts.filter(t => t.estado === 'borrador').length})</button>` : ''}
      <button class="btn fab" id="btnNuevo">+ Nuevo trabajo</button>
      <p class="muted" style="text-align:center">Los datos quedan guardados en este teléfono hasta que se envían.</p>
      <p class="pie-marca">MECATECH · SABER MULTIPLICA<br><span id="ver"></span></p>`;
    mostrarVersion();
    V.querySelectorAll('.trabajo').forEach(el => (el.onclick = () => abrir(el.dataset.uid)));
    V.querySelectorAll('[data-borrart]').forEach(b => (b.onclick = async ev => {
      ev.stopPropagation();
      const t = ts.find(x => x.uid === b.dataset.borrart);
      const txt = (Meca.idListo(t) && t.codigo ? t.codigo : 'este trabajo') + (Meca.maquina(t) ? ' · ' + Meca.maquina(t) : '');
      if (!confirm(t.estado === 'enviado' ? `¿Borrar ${txt} del teléfono? En OneDrive queda.` : `¿Borrar el borrador ${txt} y sus fotos? No se puede deshacer.`)) return;
      await borrarTrabajo(t);
      vistaLista();
    }));
    const bb = $('#btnBorrarBorr');
    if (bb) bb.onclick = async () => {
      const vac = ts.filter(t => t.estado === 'borrador');
      if (!confirm(`¿Borrar los ${vac.length} borradores y sus fotos? Los trabajos pendientes y enviados no se tocan.`)) return;
      for (const t of vac) await borrarTrabajo(t);
      vistaLista();
    };
    $('#btnNuevo').onclick = nuevo;
    const bl = $('#btnLogin'); if (bl) bl.onclick = () => MecaGraph.login();
    const bs = $('#btnSync'); if (bs) bs.onclick = () => sincronizar(false);
  }

  // La versión sale del service worker (sw.js, VERSION = 'cos-vN'): un solo lugar para cambiarla
  async function mostrarVersion() {
    let v = '';
    try { v = ((await caches.keys()).filter(k => /^cos-v\d+$/.test(k)).sort().pop() || '').replace('cos-', ''); } catch (_) {}
    const el = document.getElementById('ver'); if (el && v) el.textContent = 'Versión ' + v;
  }
  if (navigator.serviceWorker) navigator.serviceWorker.addEventListener('controllerchange', () => setTimeout(mostrarVersion, 500));

  async function borrarTrabajo(t) {
    for (const f of t.fotos || []) await Meca.store.fotoDel(f.id);
    await Meca.store.del(t.uid);
  }

  async function nuevo() {
    const ult = (await Meca.store.kvGet('ultimo_tecnico')) || (cuenta && cuenta.name) || '';
    const t = {
      uid: uid(), creado: new Date().toISOString(), estado: 'borrador',
      codigo: '', idAuto: true, fecha: hoy(), tecnico: ult,
      mediciones: [nuevaMed()], fotos: [],
    };
    await Meca.store.put(t);
    abrir(t.uid);
  }
  const nuevaMed = prev => {
    const m = { conf_concavos: '', vel: '', rotor: '', concavo: '', viento: '', zar_sup: '', zar_inf: '', cabezal: '', cola: '', ce: '', precosecha: '', obs: '' };
    if (prev) { REG.forEach(([k]) => (m[k] = prev[k])); m.conf_concavos = prev.conf_concavos || ''; }
    return m;
  };

  const nn = v => { const x = String(v == null ? '' : v).trim().replace(',', '.'); return /^-?\d+(\.\d+)?$/.test(x) ? parseFloat(x) : null; };
  const fmt = x => (Math.round(x * 10) / 10).toLocaleString('es-AR');
  function totalesHtml(m) {
    const cab = nn(m.cabezal), col = nn(m.cola), pre = nn(m.precosecha);
    if (cab === null || col === null) return '<span class="muted">Pérdida total: cargá cabezal y cola</span>';
    const cos = cab + col;
    return `<div><span>Pérdida cosechadora (cabezal + cola)</span><b>${fmt(cos)} kg/ha</b></div>` +
      `<div><span>Pérdida total ${pre !== null ? '(+ precosecha)' : '(precosecha despreciable)'}</span><b>${fmt(cos + (pre || 0))} kg/ha</b></div>`;
  }

  function anchoTxt() { const m = Meca.anchoCabezalM(actual); return m ? `= ${fmt(m)} m` : ''; }
  // Recalcula cabezal y cola de todas las mediciones con bandejas
  function recalcBandejas() {
    if (!conBandejas()) return;
    const r1 = x => x === null ? '' : String(Math.round(x * 10) / 10);
    actual.mediciones.forEach(m => {
      const r = Meca.parcialBandejas(actual, m);
      m.cola = r1(r.cola);
      m.cabezal = r1(r.cabezal);
    });
  }
  function calcHtml(m) {
    const r = Meca.parcialBandejas(actual, m);
    const fila = (n, v, falta, pide) => `<div><span>${n}</span>${v !== null ? `<b>${fmt(v)} kg/ha</b>` : `<span class="muted">${falta || pide}</span>`}</div>`;
    return fila('Pérdida total (bandejas)', r.total, r.faltaTotal, 'cargá el peso de las bandejas') +
      fila('Cola (aro, ajustada)', r.cola, r.faltaCola, 'cargá el peso del aro') +
      fila('Cabezal (total − cola)', r.cabezal, '', 'con los dos pesos') +
      (r.aviso ? `<div class="warn" style="font-size:13px">${esc(r.aviso)}</div>` : '');
  }

  const ESTADOS = ['borrador', 'listo', 'enviado'];
  const etiquetaId = t => (t.idAuto === false || t.idReservado) ? (t.codigo && t.codigo.length > 4 ? t.codigo : 'Sin ID') : 'ID al enviar';
  function reparar(t) {
    // v15: el ID se asigna al enviar. Trabajos ya enviados conservan el suyo; los no enviados pasan a automático.
    if (t.idAuto === undefined) {
      if (t.estado === 'enviado' || t.enviadoEn) { t.idAuto = false; t.idReservado = true; }
      else { t.idAuto = true; if (t.codigo && t.codigo.length > 4) t.codigoPrevio = t.codigo; t.codigo = ''; }
      Meca.store.put(t);
    }
    if (!ESTADOS.includes(t.estado)) {
      if (t.estado && !t.estado_cultivo) t.estado_cultivo = t.estado;
      t.estado = t.enviadoEn ? 'enviado' : 'borrador';
      Meca.store.put(t);
    }
    return t;
  }

  async function abrir(id) {
    actual = await Meca.store.get(id);
    if (!actual) return vistaLista();
    reparar(actual);
    tab = 'trabajo';
    $('#btnVolver').hidden = false;
    vistaTrabajo();
  }

  // ---------- EDITOR ----------
  const TABS = [['trabajo', 'Trabajo'], ['cosechadora', 'Cosechadora'], ['mediciones', 'Mediciones'], ['fotos', 'Fotos'], ['cierre', 'Observaciones'], ['enviar', 'Revisar y enviar']];

  function campo(k, etq, o = {}) {
    const v = actual[k] == null ? '' : actual[k];
    const req = o.req ? ' req' : '';
    let inp;
    if (o.tipo === 'select') inp = `<select data-k="${k}"><option value=""></option>${o.opciones.map(x => `<option ${x === v ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>`;
    else if (o.tipo === 'area') inp = `<textarea data-k="${k}" placeholder="${esc(o.ph || '')}">${esc(v)}</textarea>`;
    else inp = `<input data-k="${k}" value="${esc(v)}" type="${o.tipo || 'text'}" ${o.num ? 'inputmode="decimal"' : ''} ${o.list ? `list="${o.list}"` : ''} placeholder="${esc(o.ph || '')}" ${o.upper ? 'autocapitalize="characters"' : ''} autocomplete="off">`;
    return `<label class="f${req}"><span>${esc(etq)}</span>${inp}${o.ayuda ? `<span class="muted" style="margin-top:3px">${o.ayuda}</span>` : ''}</label>`;
  }

  // ---------- ID del trabajo: se asigna al enviar ----------
  let proxEst = { t: 0, v: '' };
  function campoId() {
    if (actual.idReservado) return `<label class="f"><span>ID del trabajo</span><div class="idfijo"><b>${esc(actual.codigo)}</b> <span class="muted">asignado</span></div></label>`;
    if (actual.idAuto !== false) return `<label class="f"><span>ID del trabajo</span><div class="idfijo"><b>Se asigna al enviar</b>
        <span class="muted" id="proxId">${proxEst.v ? 'próximo libre hoy: <b style="white-space:nowrap">' + esc(proxEst.v) + '</b>' : ''}</span>
        <a href="#" id="lnkIdManual" class="muted" style="font-size:12px">Ya tengo un ID asignado</a></div></label>`;
    return `<label class="f req"><span>ID del trabajo (asignado por la oficina)</span><input data-k="codigo" value="${esc(actual.codigo || '')}" placeholder="C26-123" autocapitalize="characters" autocomplete="off">
      <a href="#" id="lnkIdAuto" class="muted" style="font-size:12px;margin-top:3px">Asignar automáticamente al enviar</a></label>`;
  }
  async function estimarProximo() {
    if (!actual || actual.idAuto === false || actual.idReservado || !navigator.onLine || !cuenta) return;
    if (Date.now() - proxEst.t < 120e3 && proxEst.v) return;
    proxEst.t = Date.now();
    try {
      const vistos = (await Meca.store.kvGet('ids_vistos')) || {};
      const pre = Meca.cod(actual).split('-')[0];
      proxEst.v = await MecaGraph.proximoId(actual, vistos[pre]);
      const el = $('#proxId'); if (el) el.innerHTML = (el.closest('.idfijo') ? 'próximo libre hoy: ' : ' Próximo libre hoy: ') + '<b style="white-space:nowrap">' + esc(proxEst.v) + '</b>' + (el.closest('.idfijo') ? '' : '.');
    } catch (e) { console.warn('próximo ID', e); proxEst.t = 0; }
  }

  let buscandoSub = '';
  function campoSubcarpeta() {
    const real = Meca.nombreCarpetaCliente(actual);
    if (!actual.cliente_carpeta) return '';
    const conocido = Object.prototype.hasOwnProperty.call(arbol, real);
    const ops = arbol[real] || [];
    const v = actual.subcarpeta || '';
    const anio = String(new Date().getFullYear());
    const refrescar = navigator.onLine && cuenta ? ' <a href="#" id="lnkSub" style="font-size:12px">↻ actualizar</a>' : '';
    if (buscandoSub === real) return '<p class="muted" style="margin:-4px 0 10px">Buscando las subcarpetas del cliente…</p>';
    if (!ops.length && !v) {
      if (!clientes.includes(real)) return '';  // cliente nuevo
      return `<p class="muted" style="margin:-4px 0 10px">${conocido ? 'Este cliente no tiene subcarpetas: el trabajo va directo en su carpeta.' : 'Todavía no se leyeron las subcarpetas de este cliente (hace falta señal).'}${refrescar}</p>`;
    }
    const otra = v && !ops.includes(v);
    return `<label class="f"><span>Carpeta dentro del cliente${refrescar}</span>
      <select id="selSub"><option value="">Directo en la carpeta del cliente</option>
      ${ops.map(o => `<option value="${esc(o)}" ${o === v ? 'selected' : ''}>${esc(o.replace(/\//g, ' › '))}${o.split('/').pop() === anio ? '  ★' : ''}</option>`).join('')}
      <option value="__otra" ${otra ? 'selected' : ''}>Otra (escribirla)…</option></select>
      ${otra ? `<input id="inSub" value="${esc(v)}" placeholder="Ej.: Martin/2026" style="margin-top:6px">` : ''}
      <span class="muted" style="margin-top:3px">Responsable o año donde se guarda (★ = año actual). Si no existe, se crea.</span></label>`;
  }
  // Lee en el momento las subcarpetas del cliente elegido (si hay señal)
  async function buscarSub(forzar) {
    const real = Meca.nombreCarpetaCliente(actual);
    if (!real || !clientes.includes(real) || !navigator.onLine || !cuenta) return;
    if (buscandoSub === real || (!forzar && Object.prototype.hasOwnProperty.call(arbol, real))) return;
    buscandoSub = real; pintarSub();
    try {
      const r = await MecaGraph.subcarpetasCliente(real);
      if (r) { arbol[real] = r; await Meca.store.kvSet('arbol', arbol); }
    } catch (e) { console.warn(e); toast('No se pudieron leer las subcarpetas: ' + e.message, 5000); }
    buscandoSub = ''; if (actual && Meca.nombreCarpetaCliente(actual) === real) pintarSub();
  }

  function vistaTrabajo() {
    $('#subtitulo').textContent = Meca.idListo(actual) && actual.codigo && actual.codigo.length > 4 ? actual.codigo : 'Nuevo trabajo';
    const bloqueado = actual.estado === 'enviado';
    const { err } = Meca.validar(actual);
    const faltaEn = {
      trabajo: err.some(e => /ID|Cliente|Técnico|Fecha|Cultivo/.test(e)),
      cosechadora: err.some(e => /Marca|Modelo/.test(e)),
      mediciones: err.some(e => /medición/.test(e)),
    };
    let h = `<nav class="tabs">${TABS.map(([k, n]) => `<button data-tab="${k}" class="${k === tab ? 'on' : ''}">${n}${faltaEn[k] ? '<span class="dot"></span>' : ''}</button>`).join('')}</nav>`;
    if (bloqueado && tab !== 'enviar') h += `<div class="card"><b class="okc">Trabajo enviado.</b> <span class="muted">Para corregir algo, andá a "Revisar y enviar" → Reabrir.</span></div>`;
    h += `<fieldset ${bloqueado && tab !== 'enviar' ? 'disabled' : ''} style="border:0;padding:0;margin:0">`;
    if (tab === 'trabajo') h += `
      <div class="card"><h2>Trabajo</h2>
        <div class="grid2">${campoId()}${campo('fecha', 'Fecha', { req: 1, tipo: 'date' })}</div>
        ${campo('cliente_carpeta', 'Cliente', { req: 1, list: 'dlClientes', ph: 'Elegí o escribí uno nuevo', ayuda: clientes.length ? `Elegí de la lista (${clientes.length} clientes). Si es nuevo, escribí "Apellido - Razón social" y se crea la carpeta.` : 'Iniciá sesión con señal para traer la lista de clientes.' })}
        <datalist id="dlClientes">${clientes.map(c => `<option value="${esc(Meca.sinPrefijo(c))}">`).join('')}</datalist>
        <div id="subWrap">${campoSubcarpeta()}</div>
        ${campo('razon_social', 'Razón social (portada del informe)', { ph: 'Ej.: El Mallín SA' })}
        ${campo('productor', 'Productor')}
        <div class="grid2">${campo('tecnico', 'Técnico', { req: 1 })}${campo('lugar', 'Lugar / ubicación', { ph: 'Ej.: Tandil' })}</div>
      </div>
      <div class="card"><h2>Cultivo</h2>
        <div class="grid2">${campo('cultivo', 'Cultivo', { req: 1, tipo: 'select', opciones: CULTIVOS })}
        ${actual.cultivo === 'Maíz' ? campo('tipo_maiz', 'Maíz temprano / tardío', { tipo: 'select', opciones: ['Temprano', 'Tardío'] }) : '<div></div>'}</div>
        <div class="grid2">${campo('rendimiento', 'Rendimiento (kg/ha)', { num: 1 })}${campo('humedad', 'Humedad (%)', { num: 1 })}</div>
        ${campo('estado_cultivo', 'Estado del cultivo', { ph: 'Ej.: Buen estado para la recolección' })}
      </div>`;
    if (tab === 'cosechadora') h += `
      <div class="card"><h2>Cosechadora</h2>
        <div class="grid2">${campo('marca', 'Marca', { req: 1, list: 'dlMarcas' })}${campo('modelo', 'Modelo', { req: 1, ph: 'Ej.: S680' })}</div>
        <datalist id="dlMarcas">${MARCAS.map(c => `<option value="${esc(c)}">`).join('')}</datalist>
        <div class="grid2">${campo('tipo', 'Sistema de trilla', { tipo: 'select', opciones: ['Axial', 'Convencional', 'Híbrido'] })}${campo('operario', 'Operario')}</div>
        ${campo('contratista', 'Contratista / dueño')}
      </div>
      <div class="card"><h2>Cabezal</h2>
        <div class="grid2">${campo('cabezal', 'Marca y modelo', { ph: 'Ej.: Ombú 10 a 70' })}${campo('cabezal_tipo', 'Tipo de cabezal', { tipo: 'select', opciones: ['Sinfín', 'Draper', 'Maicero multihileras', 'Stripper'] })}</div>
        <div class="grid2">${campo('cabezal_pies', 'Ancho del cabezal (pies)', { num: 1, ph: 'Ej.: 35' })}<div class="muted" style="align-self:end;margin-bottom:12px" id="anchoM">${anchoTxt()}</div></div>
        ${campo('cabezal_coment', 'Comentarios del cabezal', { tipo: 'area', ph: 'Ej.: Buen estado general' })}
      </div>
      <div class="card"><h2>Configuración de la máquina</h2>
        ${campo('concavos', 'Descripción para el informe', { tipo: 'area', ph: 'Ej.: La cosechadora presentaba 1 cóncavo de trilla de soja y 2 de barrotes redondos…', ayuda: 'Si lo dejás vacío, se arma solo con la configuración de cóncavos de cada medición.' })}
      </div>`;
    if (tab === 'mediciones') {
      const gir = actual.cultivo === 'Girasol';
      if (CHICOS.includes(actual.cultivo)) {
        const bj = conBandejas();
        h += `<div class="card"><h2>Método de medición</h2>
          <label class="f"><span>Cómo se midieron las pérdidas</span><select data-k="metodo"><option value="aros" ${actual.metodo !== 'bandejas' ? 'selected' : ''}>Aros (como siempre)</option><option value="bandejas" ${actual.metodo === 'bandejas' ? 'selected' : ''}>Bandejas y aros</option></select></label>
          ${bj ? `<div class="grid3">${campo('bandeja_ancho', 'Ancho bandeja (m)', { num: 1, ph: '0,5' })}${campo('bandeja_largo', 'Largo bandeja (m)', { num: 1, ph: '1' })}${campo('bandeja_n', 'Cant. bandejas', { num: 1, ph: '4' })}</div>
          <div class="grid3">${campo('aros_n', 'Cant. aros', { num: 1, ph: '1' })}${campo('cabezal_pies', 'Ancho cabezal (pies)', { num: 1, ph: '35' })}<div class="muted" style="align-self:end;margin-bottom:12px" id="anchoM2">${anchoTxt()}</div></div>
          <p class="muted" style="margin:0">Bandejas = pérdida total de la cosechadora. Aro central (56 cm) = pérdida por cola, ajustada: g/aro ÷ 0,2463 m² × 3 m ÷ 0,9 ÷ ancho del cabezal × 10. Cabezal = total − cola.</p>` : ''}
        </div>`;
      }
      h += `<p class="muted">Cada medición arranca con las regulaciones y los cóncavos de la anterior: cambiá sólo lo que ajustaste. Marcá <b>Final</b> en la medición con la regulación final (si no marcás ninguna, se toma la última).</p>`;
      actual.mediciones.forEach((m, i) => {
        h += `<div class="card med ${m.excluir ? 'excl' : ''}" data-i="${i}">
          <div class="cab"><h3>Medición ${i + 1}${i === 0 ? ' <span class="tag">inicial</span>' : ''}${actual.med_final == i + 1 ? ' <span class="tag fin">final</span>' : ''}</h3>
            <div class="row" style="flex:none;gap:6px">
              <label class="chk"><input type="checkbox" data-final="${i}" ${actual.med_final == i + 1 ? 'checked' : ''}> Final</label>
              <label class="chk"><input type="checkbox" data-m="excluir" ${m.excluir ? 'checked' : ''}> No incluir</label>
              <button class="btn peligro chico" data-borrar="${i}" aria-label="Borrar">✕</button></div></div>
          <div class="sub">Regulaciones</div>
          <div class="grid3">${REG.map(([k, n]) => `<label class="f"><span>${n}</span><input data-m="${k}" value="${esc(m[k])}" inputmode="decimal"></label>`).join('')}</div>
          <label class="f"><span>Configuración de cóncavos</span><input data-m="conf_concavos" value="${esc(m.conf_concavos)}" placeholder="Ej.: 1 trilla soja + 2 barrotes redondos"></label>
          <div class="sub">Pérdidas</div>
          ${conBandejas() ? `<div class="grid2"><label class="f"><span>Peso en todas las bandejas (g)</span><input data-m="g_bandejas" value="${esc(m.g_bandejas)}" inputmode="decimal"></label>
            <label class="f"><span>Peso en el aro central (g)</span><input data-m="g_aro" value="${esc(m.g_aro)}" inputmode="decimal"></label></div>
            <div class="calc" data-calc="${i}">${calcHtml(m)}</div>` : ''}
          <div class="grid3">${PERD.filter(([k]) => !conBandejas() || k === 'precosecha').map(([k, n]) => `<label class="f"><span>${n}</span><input data-m="${k}" value="${esc(m[k])}" inputmode="decimal"></label>`).join('')}
          ${gir ? `<label class="f"><span>Cuerpos ext. (%)</span><input data-m="ce" value="${esc(m.ce)}" inputmode="decimal"></label>` : ''}</div>
          <div class="totales" data-tot="${i}">${totalesHtml(m)}</div>
          <label class="f"><span>Observaciones de esta medición</span><input data-m="obs" value="${esc(m.obs)}" placeholder="Ej.: se cerró la apertura, hum 14"></label>
        </div>`;
      });
      h += `<button class="btn sec full" id="btnAddMed">+ Agregar medición</button>`;
    }
    if (tab === 'fotos') {
      h += `<div class="card"><h2>Fotos</h2>
        <p class="muted">Cargá todas las fotos que quieras. Quedan como <b>"No va al informe"</b>; a las que quieras en el informe elegiles un nombre (o "Otro nombre" y escribilo): ese nombre es el epígrafe de la foto.</p>
        <div class="row"><label class="btn">📷 Sacar foto<input type="file" accept="image/*" capture="environment" id="inCam" hidden></label>
        <label class="btn sec">🖼️ Galería<input type="file" accept="image/*" multiple id="inGal" hidden></label></div></div>
        <div class="fotos" id="fotos">${actual.fotos.map((f, i) => `
          <div class="foto" data-i="${i}"><div class="fwrap"><img data-foto="${f.id}" alt="Foto ${i + 1}" title="Tocá para ver grande"><span class="lupa">🔍</span></div>
          <div class="fnom">${esc(Meca.nombresFotos(actual.fotos)[i].nombre)}</div>
          <div class="pie"><select data-f="tipo">${Meca.TIPOS_FOTO.map(([k, n]) => `<option value="${k}" ${k === f.tipo ? 'selected' : ''}>${esc(n)}</option>`).join('')}</select>
          ${f.tipo === 'otra' ? `<input data-f="desc" value="${esc(f.desc || '')}" placeholder="Ej.: púas deschaladoras gastadas">` : ''}
          <button class="btn peligro chico full" data-borrarf="${i}">Borrar</button></div></div>`).join('')}</div>`;
    }
    if (tab === 'cierre') h += `
      <div class="card"><h2>Observaciones y ajustes</h2>
        ${campo('observaciones', 'Observaciones y ajustes (una por renglón)', { tipo: 'area', ph: 'Van como viñetas en el informe' })}
        ${campo('consideraciones', 'Recomendaciones / consideraciones finales (una por renglón)', { tipo: 'area', ph: 'Ej.: Se recomendó reparar púas deschaladoras' })}
        ${campo('obs_planilla', 'Notas generales de la planilla', { tipo: 'area', ph: 'Notas sueltas del lote, del operario…' })}
      </div>
      <div class="card"><h2>Opcional (se puede completar en la oficina)</h2>
        <div class="grid2">${campo('med_inicial', 'Medición inicial (si no es la 1)', { num: 1, ph: '1' })}${campo('med_incluir', 'Mediciones a incluir', { ph: 'ej. 2-5' })}</div>
        <div class="grid2">${campo('precio', 'Precio (USD/t)', { num: 1 })}${campo('precio_texto', 'Texto del precio', { ph: 'Pizarra Rosario del día…' })}</div>
      </div>`;
    if (tab === 'enviar') h += vistaEnviar();
    h += '</fieldset>';
    V.innerHTML = h;
    enlazarEditor();
  }

  function vistaEnviar() {
    const { err, av } = Meca.validar(actual);
    const cli = Meca.nombreCarpetaCliente(actual), trab = Meca.nombreCarpetaTrabajo(actual);
    const nuevoCli = cli && clientes.length && !clientes.some(c => c.toLowerCase() === cli.toLowerCase());
    const fotos = Meca.nombresFotos(actual.fotos);
    let h = `<div class="card"><h2>Se va a crear en OneDrive</h2>
      ${Meca.idListo(actual) ? '' : `<p class="muted" style="margin-top:0">El ID (<b>C${String((actual.fecha || '').slice(0, 4) || new Date().getFullYear()).slice(2)}-xxx</b>) se asigna al enviar: la app busca el último número usado y toma el siguiente libre.<span id="proxId">${proxEst.v ? ' Próximo libre hoy: ' + esc(proxEst.v) + '.' : ''}</span></p>`}
      <div class="muted">Cosechadoras /</div><div><b>${esc(cli || '¿cliente?')}</b> ${nuevoCli ? '<span class="warn">(cliente nuevo: se crea la carpeta)</span>' : ''}</div>
      ${Meca.subcarpetas(actual).map((sc, k) => `<div style="padding-left:${(k + 1) * 14}px">/ <b>${esc(sc)}</b></div>`).join('')}
      <div style="padding-left:${(Meca.subcarpetas(actual).length + 1) * 14}px">/ <b>${esc(trab)}</b>
        <ul class="lista"><li>Datos informe.xlsx</li><li>${esc(Meca.nombrePlanilla(actual))}</li>${MecaKm.tramosValidos(actual).length ? '<li>km.docx</li>' : ''}
        <li>${esc(Meca.nombreCarpetaFotos(actual))} / ${fotos.length} fotos${fotos.length ? ': ' + fotos.map(x => esc(x.nombre)).join(', ') : ''}</li></ul></div></div>`;
    if (err.length) h += `<div class="card"><h2 class="err">Falta completar</h2><ul class="lista err">${err.map(e => `<li>${esc(e)}</li>`).join('')}</ul></div>`;
    if (av.length) h += `<div class="card"><h2 class="warn">Revisar (no impide enviar)</h2><ul class="lista warn">${av.map(e => `<li>${esc(e)}</li>`).join('')}</ul></div>`;
    if (actual.error) h += `<div class="card"><b class="err">Último intento de envío falló:</b> <span class="muted">${esc(actual.error)}</span>
      ${MecaGraph.configurado() ? `<button class="btn full" id="btnLogin2" style="margin-top:8px" ${navigator.onLine ? '' : 'disabled'}>Iniciar sesión con Microsoft</button>` : ''}</div>`;
    h += cardKm();
    h += `<div class="card">`;
    if (actual.estado === 'enviado') {
      h += `<p class="okc"><b>Enviado</b> el ${new Date(actual.enviadoEn).toLocaleString('es-AR')}</p><p class="muted">${esc(actual.rutaOneDrive || '')}</p>
        <p class="muted">Ya se puede pedir el informe: "armá el informe de la ${esc(actual.codigo)}".</p>
        <button class="btn sec full" id="btnReabrir">Reabrir para corregir</button>`;
    } else if (actual.estado === 'listo') {
      h += `<p><b class="warn">Listo, pendiente de envío.</b> Se envía solo cuando haya señal y la app esté abierta.</p>
        <button class="btn ok full" id="btnEnviarYa" ${navigator.onLine && cuenta ? '' : 'disabled'}>Enviar ahora</button>
        <div id="prog" class="progreso"></div>
        <button class="btn sec full" id="btnVolverBorrador" style="margin-top:8px">Seguir editando</button>`;
    } else {
      h += `<button class="btn full" id="btnListo" ${err.length ? 'disabled' : ''}>Marcar como listo para enviar</button>`;
    }
    h += `<div class="row" style="margin-top:10px"><button class="btn sec" id="btnZip">Descargar ZIP</button>
      <button class="btn peligro" id="btnBorrarT">Borrar trabajo</button></div>
      <p class="muted">El ZIP es un respaldo: tiene la misma carpeta, por si hay que subirla a mano.</p></div>`;
    return h;
  }

  function cardKm() {
    const km = actual.km || (actual.km = { tramos: [{ recorrido: '', km: '' }] });
    const dis = actual.estado === 'enviado' ? 'disabled' : '';
    const tot = MecaKm.totalKm(actual);
    return `<div class="card" id="cardKm"><h2>Kilómetros recorridos</h2>
      <p class="muted" style="margin-top:-4px">Se guarda en <b>km.docx</b> dentro de la carpeta del trabajo, para facturar.</p>
      ${km.tramos.map((x, i) => `<div class="row tramo" data-tr="${i}" style="gap:8px;align-items:flex-end">
          <label class="f" style="flex:1 1 auto"><span>Origen – destino</span><input data-tk="recorrido" value="${esc(x.recorrido || '')}" placeholder="Ej.: Tandil – Campo La Esperanza" ${dis}></label>
          <label class="f" style="flex:0 0 22%"><span>Km</span><input data-tk="km" value="${esc(x.km || '')}" inputmode="decimal" placeholder="0" ${dis}></label>
          ${km.tramos.length > 1 && !dis ? `<button class="btn peligro chico" data-borrtr="${i}" style="flex:none;margin-bottom:10px">✕</button>` : ''}
        </div>`).join('')}
      ${dis ? '' : '<button class="btn sec full" id="btnAddTr">+ Agregar recorrido</button>'}
      <label class="f" style="margin-top:10px"><span>Observaciones</span><textarea data-km="notas" placeholder="Ej.: km compartidos con C26-301; volvimos a buscar un repuesto" ${dis}>${esc(km.notas || '')}</textarea></label>
      <div class="totales"><div><span>KM TOTALES</span><b id="kmTot">${(Math.round(tot * 10) / 10).toLocaleString('es-AR')} km</b></div></div>
    </div>`;
  }

  // Sólo redibuja el selector de subcarpeta (sin tocar el resto del formulario ni el foco)
  function pintarSub() { const w = $('#subWrap'); if (w) { w.innerHTML = campoSubcarpeta(); enlazarSub(); } }
  function enlazarSub() {
    const ss = $('#selSub');
    if (ss) ss.onchange = () => {
      const ops = arbol[Meca.nombreCarpetaCliente(actual)] || [];
      if (ss.value === '__otra') actual.subcarpeta = actual.subcarpeta && !ops.includes(actual.subcarpeta) ? actual.subcarpeta : ' ';
      else actual.subcarpeta = ss.value;
      guardarPronto(); pintarSub();
      if (ss.value === '__otra') { const i = $('#inSub'); if (i) { i.value = i.value.trim(); i.focus(); } }
    };
    const ls = $('#lnkSub');
    if (ls) ls.onclick = ev => { ev.preventDefault(); buscarSub(true); };
    const is = $('#inSub');
    if (is) is.oninput = () => { actual.subcarpeta = is.value.replace(/\\/g, '/'); guardarPronto(); };
  }

  function enlazarEditor() {
    V.querySelectorAll('[data-tab]').forEach(b => (b.onclick = async () => { await guardarYa(); tab = b.dataset.tab; vistaTrabajo(); scrollTo(0, 0); }));
    V.querySelectorAll('[data-k]').forEach(el => {
      const ev = el.tagName === 'SELECT' ? 'change' : 'input';
      el.addEventListener(ev, () => {
        let v = el.value;
        if (el.dataset.k === 'codigo') { v = v.toUpperCase().replace(/\s/g, ''); if (v !== el.value) el.value = v; }
        actual[el.dataset.k] = v;
        if (el.dataset.k === 'tecnico') Meca.store.kvSet('ultimo_tecnico', v);
        guardarPronto();
        if (el.dataset.k === 'cultivo' || el.dataset.k === 'metodo') { recalcBandejas(); vistaTrabajo(); }
        if (['bandeja_ancho', 'bandeja_largo', 'bandeja_n', 'aros_n', 'cabezal_pies'].includes(el.dataset.k)) {
          recalcBandejas();
          ['#anchoM', '#anchoM2'].forEach(q => { const a = $(q); if (a) a.textContent = anchoTxt(); });
          V.querySelectorAll('[data-calc]').forEach(c => (c.innerHTML = calcHtml(actual.mediciones[+c.dataset.calc])));
          V.querySelectorAll('[data-tot]').forEach(c => (c.innerHTML = totalesHtml(actual.mediciones[+c.dataset.tot])));
        }
      });
    });
    // km
    V.querySelectorAll('[data-km]').forEach(el => (el.oninput = () => { actual.km[el.dataset.km] = el.value; guardarPronto(); }));
    V.querySelectorAll('.tramo').forEach(d => {
      const i = +d.dataset.tr;
      d.querySelectorAll('[data-tk]').forEach(el => (el.oninput = () => {
        actual.km.tramos[i][el.dataset.tk] = el.value; guardarPronto();
        const tt = $('#kmTot'); if (tt) tt.textContent = (Math.round(MecaKm.totalKm(actual) * 10) / 10).toLocaleString('es-AR') + ' km';
      }));
    });
    V.querySelectorAll('[data-borrtr]').forEach(b => (b.onclick = () => { actual.km.tramos.splice(+b.dataset.borrtr, 1); guardarPronto(); vistaTrabajo(); }));
    const at = $('#btnAddTr');
    if (at) at.onclick = () => { actual.km.tramos.push({ recorrido: '', km: '' }); guardarPronto(); vistaTrabajo(); };
    const ic = V.querySelector('[data-k=cliente_carpeta]');
    let realPintado = Meca.nombreCarpetaCliente(actual);
    if (ic) ic.addEventListener('change', () => {
      const real = Meca.nombreCarpetaCliente(actual);
      if (real === realPintado) return;          // mismo cliente: no tocar la subcarpeta
      realPintado = real;
      actual.subcarpeta = '';
      guardarPronto(); pintarSub(); buscarSub();
    });
    enlazarSub();
    if (tab === 'trabajo') buscarSub();
    V.querySelectorAll('.med').forEach(card => {
      const i = +card.dataset.i;
      card.querySelectorAll('[data-m]').forEach(el => el.addEventListener(el.type === 'checkbox' ? 'change' : 'input', () => {
        actual.mediciones[i][el.dataset.m] = el.type === 'checkbox' ? el.checked : el.value;
        if (el.type === 'checkbox') card.classList.toggle('excl', el.checked);
        if (['g_bandejas', 'g_aro'].includes(el.dataset.m)) { recalcBandejas(); const c = card.querySelector('[data-calc]'); if (c) c.innerHTML = calcHtml(actual.mediciones[i]); }
        if (['cabezal', 'cola', 'precosecha', 'g_bandejas', 'g_aro'].includes(el.dataset.m)) card.querySelector('[data-tot]').innerHTML = totalesHtml(actual.mediciones[i]);
        guardarPronto();
      }));
    });
    V.querySelectorAll('[data-final]').forEach(el => (el.onchange = () => {
      actual.med_final = el.checked ? String(+el.dataset.final + 1) : '';
      guardarPronto(); vistaTrabajo();
    }));
    V.querySelectorAll('[data-borrar]').forEach(b => (b.onclick = () => {
      if (!confirm('¿Borrar la medición ' + (+b.dataset.borrar + 1) + '?')) return;
      const k = +b.dataset.borrar + 1, f = +actual.med_final || 0;
      actual.mediciones.splice(k - 1, 1);
      if (f === k) actual.med_final = ''; else if (f > k) actual.med_final = String(f - 1);
      guardarPronto(); vistaTrabajo();
    }));
    const am = $('#btnAddMed');
    if (am) am.onclick = () => { actual.mediciones.push(nuevaMed(actual.mediciones[actual.mediciones.length - 1])); guardarPronto(); vistaTrabajo(); setTimeout(() => scrollTo(0, document.body.scrollHeight), 50); };
    // fotos
    const cargar = async files => {
      for (const file of files) {
        toast('Guardando foto…');
        const blob = await Meca.prepararFoto(file, MECATECH_CONFIG.fotoMaxPx || 2400);
        const id = uid();
        try { await Meca.store.fotoPut({ id, blob }); }
        catch (e) { alert('No se pudo guardar la foto (¿memoria llena?): ' + e.message); return; }
        const tipos = actual.fotos.map(f => f.tipo);
        actual.fotos.push({ id, tipo: 'no', desc: '' });
      }
      await guardarYa(); vistaTrabajo(); toast('Foto guardada');
      if (files.length === 1) verFoto(actual.fotos.length - 1);
    };
    ['#inCam', '#inGal'].forEach(s => { const el = $(s); if (el) el.onchange = () => { cargar([...el.files]); el.value = ''; }; });
    V.querySelectorAll('img[data-foto]').forEach(async img => {
      const f = await Meca.store.fotoGet(img.dataset.foto);
      if (f) { img.src = URL.createObjectURL(f.blob); }
      img.parentNode.onclick = () => verFoto(+img.closest('.foto').dataset.i);
    });
    V.querySelectorAll('.foto').forEach(card => {
      const i = +card.dataset.i;
      card.querySelectorAll('[data-f]').forEach(el => el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => {
        actual.fotos[i][el.dataset.f] = el.value; guardarPronto();
        if (el.tagName === 'SELECT') vistaTrabajo();
      }));
    });
    V.querySelectorAll('[data-borrarf]').forEach(b => (b.onclick = async () => {
      if (!confirm('¿Borrar esta foto?')) return;
      const [f] = actual.fotos.splice(+b.dataset.borrarf, 1);
      await Meca.store.fotoDel(f.id); await guardarYa(); vistaTrabajo();
    }));
    // ID
    const lm = $('#lnkIdManual'); if (lm) lm.onclick = async e => { e.preventDefault(); actual.idAuto = false; actual.codigo = actual.codigoPrevio || ''; await guardarYa(); vistaTrabajo(); };
    const la = $('#lnkIdAuto'); if (la) la.onclick = async e => { e.preventDefault(); actual.idAuto = true; actual.codigo = ''; await guardarYa(); vistaTrabajo(); };
    if ($('#proxId')) estimarProximo();
    // enviar
    const on = (id, fn) => { const el = $(id); if (el) el.onclick = fn; };
    on('#btnListo', async () => { actual.estado = 'listo'; actual.error = null; await guardarYa(); vistaTrabajo(); sincronizar(true); });
    on('#btnVolverBorrador', async () => { actual.estado = 'borrador'; await guardarYa(); vistaTrabajo(); });
    on('#btnReabrir', async () => {
      if (!confirm('Al volver a enviar se reemplazan los archivos en OneDrive. Si en la oficina ya modificaron el Excel, esos cambios se pierden. ¿Reabrir?')) return;
      actual.estado = 'borrador'; await guardarYa(); tab = 'trabajo'; vistaTrabajo();
    });
    on('#btnEnviarYa', () => enviarUno(actual.uid));
    on('#btnZip', descargarZip);
    on('#btnLogin2', async () => { await guardarYa(); MecaGraph.login(); });
    on('#btnBorrarT', async () => {
      if (!confirm(actual.estado === 'enviado' ? '¿Borrar del teléfono? (En OneDrive queda)' : '¿Borrar este trabajo y sus fotos del teléfono? No se puede deshacer.')) return;
      await borrarTrabajo(actual); actual = null; vistaLista();
    });
  }

  // Vista grande de la foto, para chequear que sea la correcta (con anterior / siguiente)
  async function verFoto(i) {
    const fotos = actual.fotos;
    if (!fotos[i]) return;
    const nom = Meca.nombresFotos(fotos)[i].nombre;
    const tipo = (Meca.TIPOS_FOTO.find(x => x[0] === fotos[i].tipo) || [, ''])[1];
    const f = await Meca.store.fotoGet(fotos[i].id);
    let ov = $('#visor');
    if (!ov) { ov = document.createElement('div'); ov.id = 'visor'; document.body.appendChild(ov); }
    const url = f ? URL.createObjectURL(f.blob) : '';
    ov.innerHTML = `<div class="vtop"><div><b>Foto ${i + 1} de ${fotos.length}</b><div class="muted2">${esc(tipo)} · ${esc(nom)}</div></div><button class="vbtn" id="vCerrar" aria-label="Cerrar">✕</button></div>
      <img src="${url}" alt="">
      <div class="vbot"><button class="vbtn" id="vAnt" ${i ? '' : 'disabled'}>‹ Anterior</button><button class="vbtn" id="vSig" ${i < fotos.length - 1 ? '' : 'disabled'}>Siguiente ›</button></div>`;
    ov.classList.add('on');
    const cerrar = () => { ov.classList.remove('on'); ov.innerHTML = ''; if (url) URL.revokeObjectURL(url); };
    $('#vCerrar').onclick = cerrar;
    $('#vAnt').onclick = () => { if (url) URL.revokeObjectURL(url); verFoto(i - 1); };
    $('#vSig').onclick = () => { if (url) URL.revokeObjectURL(url); verFoto(i + 1); };
  }

  async function descargarZip() {
    await guardarYa();
    toast('Armando ZIP…');
    const zip = new JSZip();
    const base = [Meca.nombreCarpetaCliente(actual), ...Meca.subcarpetas(actual), Meca.nombreCarpetaTrabajo(actual)].join('/') + '/';
    for (const a of await Meca.archivosTrabajo(Object.assign({}, actual, { codigo: Meca.cod(actual) }))) zip.file(base + [...a.ruta, a.nombre].join('/'), a.blob);
    const blob = await zip.generateAsync({ type: 'blob' });
    const nombre = Meca.nombreCarpetaTrabajo(actual) + '.zip';
    const file = new File([blob], nombre, { type: 'application/zip' });
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      try { await navigator.share({ files: [file], title: nombre }); return; } catch (e) { if (e.name === 'AbortError') return; }
    }
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = nombre; a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  }

  // ---------- SINCRONIZACIÓN ----------
  async function enviarUno(id) {
    if (subiendo) return;
    subiendo = true;
    const prog = m => { const p = $('#prog'); if (p) p.textContent = m; };
    try {
      await guardarYa();
      const t = await Meca.store.get(id);
      if (!t.idReservado) {
        const vistos = (await Meca.store.kvGet('ids_vistos')) || {};
        t.codigo = await MecaGraph.asignarId(t, vistos[Meca.cod(t).split('-')[0]], prog);
        t.idReservado = true; await Meca.store.put(t);
        if (actual && actual.uid === id) { actual.codigo = t.codigo; actual.idReservado = true; }
        proxEst = { t: 0, v: '' };
      }
      const archivos = await Meca.archivosTrabajo(t);
      const ruta = await MecaGraph.subirTrabajo(t, archivos, prog);
      t.estado = 'enviado'; t.enviadoEn = new Date().toISOString(); t.rutaOneDrive = ruta; t.error = null;
      await Meca.store.put(t);
      if (actual && actual.uid === id) actual = t;
      const cli = Meca.nombreCarpetaCliente(t);
      if (!clientes.includes(cli)) { clientes.push(cli); Meca.setClientes(clientes); Meca.store.kvSet('clientes', clientes); }
      toast(`✓ ${t.codigo} enviado a OneDrive`, 3500);
      return true;
    } catch (e) {
      console.error(e);
      const t = await Meca.store.get(id);
      t.error = e.message; await Meca.store.put(t);
      if (actual && actual.uid === id) actual.error = e.message;
      toast(e instanceof MecaGraph.NecesitaLogin ? e.message : 'No se pudo enviar: ' + e.message, 5000);
      if (e instanceof MecaGraph.NecesitaLogin) { sesionVencida = true; pintarRed(); }
      return false;
    } finally {
      subiendo = false;
      if (actual) vistaTrabajo(); else vistaLista();
    }
  }
  async function sincronizar(silencioso) {
    if (!navigator.onLine || !cuenta || subiendo) return;
    const pend = (await Meca.store.all()).filter(t => t.estado === 'listo');
    if (!pend.length) { if (!silencioso) toast('No hay trabajos pendientes'); return; }
    for (const t of pend) { if (!(await enviarUno(t.uid))) break; }
  }
  async function actualizarClientes() {
    if (!navigator.onLine || !cuenta) return;
    try {
      clientes = await MecaGraph.listarClientes(); Meca.setClientes(clientes);
      await Meca.store.kvSet('clientes', clientes);
      const ult = (await Meca.store.kvGet('arbol_fecha')) || 0;
      if (Date.now() - ult > 6 * 3600e3 || !Object.keys(arbol).length) {
        MecaGraph.arbolClientes().then(async a => {
          arbol = Object.assign({}, arbol, a); await Meca.store.kvSet('arbol', a); await Meca.store.kvSet('arbol_fecha', Date.now());
          const iv = (await Meca.store.kvGet('ids_vistos')) || {}; Object.entries(MecaGraph.idsVistos).forEach(([k, v]) => (iv[k] = Math.max(iv[k] || 0, v))); await Meca.store.kvSet('ids_vistos', iv);
          if (actual && tab === 'trabajo' && document.activeElement?.tagName !== 'INPUT') vistaTrabajo();
        }).catch(e => console.warn('arbol', e));
      }
    } catch (e) {
      console.warn(e);
      if (e instanceof MecaGraph.NecesitaLogin) { sesionVencida = true; pintarRed(); if (!actual) vistaLista(); }
      else toast('No se pudo leer la carpeta Cosechadoras: ' + e.message, 6000);
    }
  }

  // ---------- arranque ----------
  $('#btnVolver').onclick = vistaLista;
  (async () => {
    if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
    clientes = (await Meca.store.kvGet('clientes')) || []; Meca.setClientes(clientes);
    arbol = (await Meca.store.kvGet('arbol')) || {};
    pintarRed();
    await vistaLista();
    cuenta = await MecaGraph.init();
    pintarRed();
    if (!actual) await vistaLista();
    await actualizarClientes();
    sincronizar(true);
  })();
  // Actualización automática: busca versión nueva al abrir y al volver a la app;
  // cuando la nueva toma el control, recarga (en la lista enseguida; con un trabajo abierto, al volver a la lista).
  let hayNueva = false;
  if ('serviceWorker' in navigator) {
    const hadCtrl = !!navigator.serviceWorker.controller;
    navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).then(reg => {
      const buscar = () => navigator.onLine && reg.update().catch(() => {});
      document.addEventListener('visibilitychange', () => { if (!document.hidden) buscar(); });
      addEventListener('online', buscar);
    }).catch(e => console.warn('SW', e));
    navigator.serviceWorker.addEventListener('controllerchange', async () => {
      if (!hadCtrl) return; // primera instalación: no hace falta recargar
      await guardarYa();
      if (!actual) location.reload();
      else { hayNueva = true; toast('Hay una versión nueva de la app: se aplica al volver a la lista', 5000); }
    });
  }
  // test hooks
  window.__app = { vistaLista, abrir };
})();
