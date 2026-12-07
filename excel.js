// Generación de la planilla de mediciones y de "Datos informe.xlsx" con el MISMO formato
// que usa el generador de informes (_Generador informes cosechadoras).
(function () {
  const AZUL = '1F3864';

  // Mismas etiquetas que crear_datos_informe_cos.py (CAMPOS). No cambiar el texto.
  const CAMPOS = [
    ['_sec', 'TRABAJO', ''],
    ['id', 'ID', 'C26-xxx'],
    ['razon_social', 'Razón social (portada)', 'Cliente que va en la portada. Vacío = Productor'],
    ['productor', 'Productor', 'Tabla "Datos principales". Vacío = se toma del nombre de la carpeta'],
    ['tecnico', 'Técnico', 'Nombre y apellido'],
    ['fecha', 'Fecha', 'dd/mm/aaaa. Vacío = la de la planilla'],
    ['lugar', 'Lugar', 'Vacío = "Ubicación" de la planilla'],
    ['_sec', 'CULTIVO', ''],
    ['cultivo', 'Cultivo', 'Soja, Maíz, Girasol, Trigo, Cebada, Sorgo… (Girasol usa el modelo con cuerpos extraños)'],
    ['tipo_maiz', 'Maíz temprano / tardío', 'Sólo maíz: define la tolerancia de cabezal (40 / 60 kg/ha)'],
    ['rendimiento', 'Rendimiento (kg/ha)', 'Vacío = "Rinde prom" de la planilla'],
    ['humedad', 'Humedad (%)', 'Vacío = se busca "hum NN" en las observaciones de la planilla'],
    ['estado', 'Estado del cultivo', 'Ej.: Buen estado para la recolección'],
    ['_sec', 'COSECHADORA', ''],
    ['contratista', 'Contratista', 'Vacío = "Dueño" de la planilla'],
    ['tipo', 'Tipo', 'Axial / Convencional / Híbrido'],
    ['marca', 'Marca', 'Vacío = se toma del nombre de la carpeta'],
    ['modelo', 'Modelo', 'Vacío = se toma del nombre de la carpeta'],
    ['bloque', 'Máquina en la planilla', 'Sólo si la planilla tiene varias máquinas: texto de la celda "Máquina" (ej. JD S670)'],
    ['cabezal', 'Cabezal (marca y modelo)', 'Ej.: Ombú 10 a 70'],
    ['cabezal_coment', 'Cabezal: comentarios generales', 'Ej.: Buen estado general'],
    ['_sec', 'MEDICIONES', ''],
    ['mediciones', 'Mediciones a incluir', 'Ej.: 4-7 o 1,3,5. Vacío = todas'],
    ['med_inicial', 'Medición inicial (antes del ajuste)', 'N° de medición. Vacío = la primera'],
    ['med_final', 'Medición final (en negrita)', 'N° de medición. Vacío = la última'],
    ['precosecha', 'Pérdidas de precosecha (kg/ha)', 'Número o "Despreciables". Vacío = Despreciables'],
    ['_sec', 'PRECIO', ''],
    ['precio', 'Precio (USD/t)', 'Para el recupero en USD/ha'],
    ['precio_texto', 'Texto del precio', 'Ej.: Precio Pizarra de Rosario del día 05/05/2026. Vacío = se arma con precio y fecha'],
    ['_sec', 'TEXTOS', ''],
    ['concavos', 'Configuración de la máquina', 'Ej.: La cosechadora presentaba 1 cóncavo de trilla de soja y 2 de barrotes redondos…'],
    ['observaciones', 'Observaciones y ajustes', 'Una por renglón (Alt+Enter). Van como viñetas debajo de las tablas'],
    ['consideraciones', 'Consideraciones finales adicionales', 'Una por renglón: recomendaciones (ej.: Se recomendó reparar púas deschaladoras)'],
  ];

  function num(v) {
    if (v === null || v === undefined) return null;
    const s = String(v).trim().replace('%', '').replace(/\s/g, '');
    if (/^-?\d+(?:[.,]\d+)?$/.test(s)) return parseFloat(s.replace(',', '.'));
    return null;
  }
  // número si es número, texto si no, null si vacío
  function val(v) {
    if (v === null || v === undefined || String(v).trim() === '') return null;
    const n = num(v);
    return n === null ? String(v).trim() : n;
  }
  function fechaTxt(iso) {
    if (!iso) return null;
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
    return m ? `${m[3]}/${m[2]}/${m[1]}` : iso;
  }
  const hdrFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + AZUL } };

  async function planilla(t) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Hoja1');
    const maquina = [t.marca, t.modelo].filter(Boolean).join(' ');
    const meta = [
      ['Máquina', maquina],
      ['Operario', t.operario],
      ['Dueño', t.contratista],
      ['Fecha', fechaTxt(t.fecha)],
      ['Ubicación', t.lugar],
      ['Cultivo', t.cultivo],
      ['Rinde prom', val(t.rendimiento)],
      ['Observaciones', t.obs_planilla],
    ];
    meta.forEach(([k, v], i) => {
      ws.getCell(i + 1, 1).value = k;
      ws.getCell(i + 1, 1).font = { bold: true };
      if (v !== null && v !== undefined && v !== '') ws.getCell(i + 1, 2).value = v;
    });
    // tabla de mediciones: F..O, Q, R (mismos encabezados que la planilla en blanco)
    const cols = [
      ['F', 'Medición'], ['G', 'Vel.avance'], ['H', 'RPM Rotor '], ['I', 'Cóncavo'], ['J', 'RPM viento'],
      ['K', 'Zaranda sup'], ['L', 'Zaranda inf'], ['M', 'Perd.Cabezal'], ['N', 'Pérd. Cola'],
      ['O', 'Observaciones'], ['P', 'Configuración'], ['Q', 'Cuerpos ext. (%)'], ['R', 'Precosecha (kg/ha)'],
    ];
    cols.forEach(([c, h]) => {
      const cell = ws.getCell(c + '1');
      cell.value = h;
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = hdrFill;
    });
    const claves = { G: 'vel', H: 'rotor', I: 'concavo', J: 'viento', K: 'zar_sup', L: 'zar_inf', P: 'conf_concavos', M: 'cabezal', N: 'cola', Q: 'ce', R: 'precosecha' };
    (t.mediciones || []).forEach((m, i) => {
      const r = i + 2;
      ws.getCell('F' + r).value = i + 1;
      for (const [c, k] of Object.entries(claves)) {
        const v = val(m[k]);
        if (v !== null) ws.getCell(c + r).value = v;
      }
      if (m.obs && m.obs.trim()) ws.getCell('O' + r).value = m.obs.trim();
    });
    if (t.metodo === 'bandejas' && ['Colza', 'Camelina', 'Trébol blanco'].includes(t.cultivo)) {
      [['T', 'Método'], ['U', 'Peso bandejas (g)'], ['V', 'Peso aro central (g)']].forEach(([c, h]) => {
        const cell = ws.getCell(c + '1'); cell.value = h; cell.font = { bold: true, color: { argb: 'FFFFFFFF' } }; cell.fill = hdrFill;
      });
      (t.mediciones || []).forEach((m, i) => {
        ws.getCell('T' + (i + 2)).value = 'Bandejas y aro';
        if (val(m.g_bandejas) !== null) ws.getCell('U' + (i + 2)).value = val(m.g_bandejas);
        if (val(m.g_aro) !== null) ws.getCell('V' + (i + 2)).value = val(m.g_aro);
      });
      const f = (t.mediciones || []).length + 3;
      ws.getCell('T' + f).value = `Bandejas: ${t.bandeja_n} de ${t.bandeja_ancho} × ${t.bandeja_largo} m. Aros: ${t.aros_n || 1} (56 cm). Ancho cabezal: ${t.cabezal_pies} pies. Cabezal y cola calculados (cola = g/aro ÷ 0,2463 × 3 ÷ 0,9 ÷ ancho cabezal × 10; cabezal = total bandejas − cola).`;
      ws.getColumn('U').width = 18; ws.getColumn('V').width = 20;
    }
    ws.getColumn('A').width = 16; ws.getColumn('B').width = 28;
    'FGHIJKLMN'.split('').forEach(c => (ws.getColumn(c).width = 12));
    ws.getColumn('O').width = 40; ws.getColumn('P').width = 34; ws.getColumn('Q').width = 15; ws.getColumn('R').width = 18;
    return wb.xlsx.writeBuffer();
  }

  // "Medición 1 y 2: … / Medición 3: …" agrupando mediciones seguidas con la misma configuración
  function textoConcavos(meds) {
    const g = [];
    meds.forEach((m, i) => {
      const c = (m.conf_concavos || '').trim();
      if (!c) return;
      const u = g[g.length - 1];
      if (u && u.c === c && u.ns[u.ns.length - 1] === i) u.ns.push(i + 1); else g.push({ c, ns: [i + 1] });
    });
    if (!g.length) return null;
    if (g.length === 1) return 'La cosechadora presentaba ' + g[0].c.replace(/^./, x => x.toLowerCase()) + '.';
    const lista = ns => ns.length === 1 ? 'Medición ' + ns[0] : 'Mediciones ' + ns.slice(0, -1).join(', ') + ' y ' + ns[ns.length - 1];
    return g.map(x => `${lista(x.ns)}: ${x.c}`).join('\n');
  }

  async function datosInforme(t) {
    const v = {
      id: t.codigo,
      razon_social: t.razon_social,
      productor: t.productor,
      tecnico: t.tecnico,
      fecha: fechaTxt(t.fecha),
      lugar: t.lugar,
      cultivo: t.cultivo,
      tipo_maiz: t.cultivo === 'Maíz' ? t.tipo_maiz : null,
      rendimiento: val(t.rendimiento),
      humedad: val(t.humedad),
      estado: t.estado_cultivo,
      contratista: t.contratista,
      tipo: t.tipo,
      marca: t.marca,
      modelo: t.modelo,
      cabezal: [t.cabezal, t.cabezal_tipo && t.cabezal ? `(${t.cabezal_tipo})` : t.cabezal_tipo].filter(Boolean).join(' ') || null,
      cabezal_coment: t.cabezal_coment,
      mediciones: t.med_incluir,
      med_inicial: val(t.med_inicial),
      med_final: val(t.med_final),
      precosecha: val(t.precosecha_gral),
      precio: val(t.precio),
      precio_texto: t.precio_texto,
      concavos: t.concavos || textoConcavos(t.mediciones || []),
      observaciones: t.observaciones,
      consideraciones: t.consideraciones,
    };
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Datos');
    ws.addRow(['Campo', 'Valor', 'Ayuda']);
    ws.getRow(1).eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = hdrFill; });
    const thin = { style: 'thin', color: { argb: 'FFBFBFBF' } };
    for (const [k, etq, ayuda] of CAMPOS) {
      if (k === '_sec') {
        const row = ws.addRow([etq]);
        const r = row.number;
        ws.getCell(r, 1).font = { bold: true, color: { argb: 'FF' + AZUL } };
        ws.getCell(r, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
        ws.mergeCells(r, 1, r, 3);
        continue;
      }
      const x = v[k];
      const row = ws.addRow([etq, x === undefined || x === '' ? null : x, ayuda]);
      const r = row.number;
      ws.getCell(r, 2).alignment = { wrapText: true, vertical: 'top' };
      ws.getCell(r, 3).font = { italic: true, color: { argb: 'FF808080' }, size: 9 };
      for (let c = 1; c <= 3; c++) ws.getCell(r, c).border = { bottom: thin };
      if (['observaciones', 'consideraciones', 'concavos', 'estado', 'cabezal_coment'].includes(k)) ws.getRow(r).height = 60;
      if (k === 'tipo') ws.getCell(r, 2).dataValidation = { type: 'list', allowBlank: true, formulae: ['"Axial,Convencional,Híbrido"'] };
      if (k === 'tipo_maiz') ws.getCell(r, 2).dataValidation = { type: 'list', allowBlank: true, formulae: ['"Temprano,Tardío"'] };
    }
    ws.getColumn(1).width = 36; ws.getColumn(2).width = 60; ws.getColumn(3).width = 60;

    const wm = wb.addWorksheet('Mediciones');
    wm.addRow(['N° medición', 'Incluir (sí/no)', 'Precosecha (kg/ha)', 'Cuerpos extraños (%)', 'Comentario']);
    wm.getRow(1).eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = hdrFill; });
    const nmed = Math.max(10, (t.mediciones || []).length);
    for (let n = 1; n <= nmed; n++) {
      const m = (t.mediciones || [])[n - 1];
      wm.addRow([n, m && m.excluir ? 'no' : null]);
    }
    wm.getCell('G1').value = 'Opcional. Completar sólo si hace falta: excluir mediciones, precosecha o cuerpos extraños (girasol) por medición.';
    wm.getCell('G1').font = { italic: true, color: { argb: 'FF808080' } };
    [12, 14, 18, 20, 50].forEach((w, i) => (wm.getColumn(i + 1).width = w));
    return wb.xlsx.writeBuffer();
  }

  window.MecaExcel = { planilla, datosInforme, CAMPOS };
})();
