// Almacenamiento local (IndexedDB) y armado de nombres/archivos de la carpeta del trabajo.
(function () {
  const DB = 'mecatech-cosechadoras', VER = 1;
  let _db;
  function open() {
    if (_db) return Promise.resolve(_db);
    return new Promise((res, rej) => {
      const rq = indexedDB.open(DB, VER);
      rq.onupgradeneeded = () => {
        const db = rq.result;
        if (!db.objectStoreNames.contains('trabajos')) db.createObjectStore('trabajos', { keyPath: 'uid' });
        if (!db.objectStoreNames.contains('fotos')) db.createObjectStore('fotos', { keyPath: 'id' });
        if (!db.objectStoreNames.contains('kv')) db.createObjectStore('kv');
      };
      rq.onsuccess = () => { _db = rq.result; res(_db); };
      rq.onerror = () => rej(rq.error);
    });
  }
  async function tx(store, mode, fn) {
    const db = await open();
    return new Promise((res, rej) => {
      const t = db.transaction(store, mode);
      const s = t.objectStore(store);
      let out;
      const r = fn(s);
      if (r && 'onsuccess' in r) r.onsuccess = () => (out = r.result);
      t.oncomplete = () => res(out);
      t.onerror = () => rej(t.error);
      t.onabort = () => rej(t.error || new Error('Transacción abortada (¿sin espacio?)'));
    });
  }
  const store = {
    all: () => tx('trabajos', 'readonly', s => s.getAll()),
    get: uid => tx('trabajos', 'readonly', s => s.get(uid)),
    put: t => { t.modificado = new Date().toISOString(); return tx('trabajos', 'readwrite', s => s.put(t)); },
    del: uid => tx('trabajos', 'readwrite', s => s.delete(uid)),
    fotoGet: id => tx('fotos', 'readonly', s => s.get(id)),
    fotoPut: f => tx('fotos', 'readwrite', s => s.put(f)),
    fotoDel: id => tx('fotos', 'readwrite', s => s.delete(id)),
    kvGet: k => tx('kv', 'readonly', s => s.get(k)),
    kvSet: (k, v) => tx('kv', 'readwrite', s => s.put(v, k)),
  };

  // Caracteres no permitidos por OneDrive/Windows
  function limpio(s) {
    return String(s || '').replace(/[<>:"/\\|?*\u0000-\u001f]/g, '').replace(/\s+/g, ' ').trim().replace(/[. ]+$/, '');
  }
  const maquina = t => [t.marca, t.modelo].filter(Boolean).join(' ').trim();

  function nombreCarpetaTrabajo(t) {
    return limpio(`${t.codigo} ${maquina(t)}` + (t.cultivo ? ` - ${t.cultivo}` : ''));
  }
  // Nombre visible del cliente: sin el "Cosechadora" de adelante
  const sinPrefijo = c => String(c || '').replace(/^\s*cosechadoras?\b[\s\-–]*/i, '').trim();
  const clave = c => limpio(sinPrefijo(c)).toLowerCase();
  let CLIENTES = [];   // nombres reales de carpeta en OneDrive (los carga app.js)
  function setClientes(l) { CLIENTES = l || []; }
  // Carpeta real: si coincide con una existente se usa tal cual; si no, "Cosechadora <cliente>"
  function nombreCarpetaCliente(t) {
    const pref = (window.MECATECH_CONFIG && MECATECH_CONFIG.prefijoCliente) || 'Cosechadora ';
    const c = limpio(t.cliente_carpeta);
    if (!c) return '';
    const hit = CLIENTES.find(x => clave(x) === clave(c));
    if (hit) return hit;
    return limpio(pref + sinPrefijo(c));
  }
  // Subcarpeta dentro del cliente (ej. "Nougues (Pehuajofe)/2026") -> ['Nougues (Pehuajofe)', '2026']
  function subcarpetas(t) {
    return String(t.subcarpeta || '').split('/').map(limpio).filter(Boolean);
  }
  function rutaCompleta(t) {
    return [nombreCarpetaCliente(t), ...subcarpetas(t), nombreCarpetaTrabajo(t)].join(' / ');
  }
  function nombreCarpetaFotos(t) {
    return limpio('Fotos - Ubicación' + (t.lugar ? ' ' + t.lugar : ''));
  }
  function nombrePlanilla(t) {
    const cli = t.razon_social || t.productor || sinPrefijo(nombreCarpetaCliente(t));
    return limpio(`${t.codigo} Planilla cosechadora - ${cli}`) + '.xlsx';
  }

  // Tipos de foto -> nombre de archivo que entiende el generador (epígrafe automático)
  const TIPOS_FOTO = [
    ['no', 'No va al informe'],
    ['cosechadora', 'Informe: Cosechadora evaluada (Figura 1)'],
    ['trilla', 'Informe: Cóncavos de trilla'],
    ['separacion', 'Informe: Cóncavos de separación'],
    ['calidad final', 'Informe: Calidad del material (config. final)'],
    ['cabezal', 'Informe: Cabezal'],
    ['zarandas', 'Informe: Zarandas'],
    ['otra', 'Informe: Otro nombre (escribirlo)'],
  ];
  // Devuelve [{foto, nombre}] con nombres únicos: trilla.jpg, trilla 2.jpg, ...
  function nombresFotos(fotos) {
    const usados = {};
    let nNo = 0;
    return fotos.map(f => {
      let base;
      if (f.tipo === 'no') { nNo++; base = 'IMG_' + String(nNo).padStart(4, '0'); }
      else if (f.tipo === 'otra') base = limpio(f.desc) || 'IMG_otra_' + (++nNo);
      else base = f.tipo;
      base = base.replace(/\.(jpe?g|png)$/i, '');
      const k = base.toLowerCase();
      usados[k] = (usados[k] || 0) + 1;
      const nombre = usados[k] > 1 ? `${base} ${usados[k]}` : base;
      return { foto: f, nombre: nombre + '.jpg' };
    });
  }

  // Lista completa de archivos a subir: [{ruta:[subcarpetas...], nombre, blob}]
  async function archivosTrabajo(t) {
    const out = [];
    const xl = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    out.push({ ruta: [], nombre: 'Datos informe.xlsx', blob: new Blob([await MecaExcel.datosInforme(t)], { type: xl }) });
    out.push({ ruta: [], nombre: nombrePlanilla(t), blob: new Blob([await MecaExcel.planilla(t)], { type: xl }) });
    if (window.MecaKm && MecaKm.tramosValidos(t).length) out.push({ ruta: [], nombre: 'km.docx', blob: await MecaKm.generar(t) });
    const cf = nombreCarpetaFotos(t);
    for (const { foto, nombre } of nombresFotos(t.fotos || [])) {
      const f = await store.fotoGet(foto.id);
      if (f && f.blob) out.push({ ruta: [cf], nombre, blob: f.blob, fotoId: foto.id });
    }
    return out;
  }

  // Achica la foto (lado mayor = maxPx) respetando la orientación EXIF.
  async function prepararFoto(file, maxPx) {
    try {
      const bmp = await createImageBitmap(file, { imageOrientation: 'from-image' });
      const k = Math.min(1, maxPx / Math.max(bmp.width, bmp.height));
      const w = Math.round(bmp.width * k), h = Math.round(bmp.height * k);
      const cv = document.createElement('canvas');
      cv.width = w; cv.height = h;
      cv.getContext('2d').drawImage(bmp, 0, 0, w, h);
      bmp.close && bmp.close();
      const blob = await new Promise(r => cv.toBlob(r, 'image/jpeg', 0.85));
      if (blob) return blob;
    } catch (e) { console.warn('No se pudo achicar la foto, se guarda original', e); }
    return file;
  }

  function validar(t) {
    const err = [], av = [];
    if (!/^[A-Z]\d{2}-\d{2,3}$/.test(t.codigo || '')) err.push('ID del trabajo (formato C26-123)');
    if (!t.cliente_carpeta) err.push('Cliente (carpeta)');
    if (!t.marca) err.push('Marca');
    if (!t.modelo) err.push('Modelo');
    if (!t.cultivo) err.push('Cultivo');
    if (!t.tecnico) err.push('Técnico');
    if (!t.fecha) err.push('Fecha');
    const meds = (t.mediciones || []).filter(m => m.cabezal !== '' && m.cabezal != null || m.cola !== '' && m.cola != null);
    if (!meds.length) err.push('Al menos una medición con pérdidas de cabezal o cola');
    if (t.cultivo === 'Maíz' && !t.tipo_maiz) av.push('Maíz: falta indicar temprano / tardío');
    if (!t.tipo) av.push('Falta sistema de trilla (Axial / Convencional / Híbrido)');
    if (!t.humedad) av.push('Falta humedad del grano');
    if (!t.rendimiento) av.push('Falta rendimiento');
    if (!t.cabezal_coment) av.push('Faltan comentarios del cabezal (el informe los pide)');
    const tipos = (t.fotos || []).map(f => f.tipo);
    if (window.MecaKm && !MecaKm.tramosValidos(t).length) av.push('No se cargaron los km recorridos (sin eso no se arma km.docx para facturar)');
    if (!tipos.includes('cosechadora')) av.push('No hay foto "Cosechadora evaluada"');
    if (!tipos.includes('trilla')) av.push('No hay foto de cóncavos de trilla');
    if (!tipos.includes('calidad final')) av.push('No hay foto de calidad del material');
    if (t.cultivo === 'Girasol' && !(t.mediciones || []).some(m => m.ce !== '' && m.ce != null)) av.push('Girasol: no se cargaron cuerpos extraños');
    return { err, av };
  }

  window.Meca = { subcarpetas, rutaCompleta, sinPrefijo, setClientes, store, limpio, maquina, nombreCarpetaTrabajo, nombreCarpetaCliente, nombreCarpetaFotos, nombrePlanilla, TIPOS_FOTO, nombresFotos, archivosTrabajo, prepararFoto, validar };
})();
