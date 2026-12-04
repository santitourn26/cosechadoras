// Registro de km recorridos: completa la plantilla km.docx (la misma que usa la secretaria para facturar).
(function () {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const nn = v => { const x = String(v == null ? '' : v).trim().replace(',', '.'); return /^-?\d+(\.\d+)?$/.test(x) ? parseFloat(x) : null; };
  const fechaTxt = iso => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || ''); return m ? `${m[3]}/${m[2]}/${m[1]}` : (iso || ''); };

  function tramosValidos(t) {
    return ((t.km && t.km.tramos) || []).filter(x => (x.recorrido || '').trim() || nn(x.km) !== null);
  }
  function totalKm(t) {
    return tramosValidos(t).reduce((s, x) => s + (nn(x.km) || 0), 0);
  }

  // Escribe texto en el primer párrafo de una celda (reemplaza lo que tenga)
  function setCelda(doc, tc, texto) {
    let p = tc.getElementsByTagNameNS(W, 'p')[0];
    if (!p) { p = doc.createElementNS(W, 'w:p'); tc.appendChild(p); }
    Array.from(p.getElementsByTagNameNS(W, 'r')).forEach(r => r.parentNode.removeChild(r));
    const lineas = String(texto == null ? '' : texto).split('\n');
    const r = doc.createElementNS(W, 'w:r');
    lineas.forEach((l, i) => {
      if (i) r.appendChild(doc.createElementNS(W, 'w:br'));
      const tt = doc.createElementNS(W, 'w:t');
      tt.setAttribute('xml:space', 'preserve');
      tt.textContent = l;
      r.appendChild(tt);
    });
    p.appendChild(r);
  }
  const celdas = tr => Array.from(tr.childNodes).filter(n => n.localName === 'tc');
  const filas = tbl => Array.from(tbl.childNodes).filter(n => n.localName === 'tr');

  async function generar(t) {
    const resp = await fetch('plantillas/km.docx');
    if (!resp.ok) throw new Error('No se encontró la plantilla km.docx');
    const zip = await JSZip.loadAsync(await resp.arrayBuffer());
    const xml = await zip.file('word/document.xml').async('string');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const tablas = Array.from(doc.getElementsByTagNameNS(W, 'tbl'));
    const km = t.km || {};

    // Tabla 1: ID, técnico(s), vehículo
    const f0 = filas(tablas[0]);
    setCelda(doc, celdas(f0[0])[1], t.codigo || '');
    setCelda(doc, celdas(f0[1])[1], t.tecnico || '');
    

    // Tabla 2: recorridos (si hay más tramos que filas, se agregan filas)
    const tbl = tablas[1];
    const tramos = tramosValidos(t);
    let f1 = filas(tbl);
    while (f1.length - 1 < tramos.length) { tbl.appendChild(f1[f1.length - 1].cloneNode(true)); f1 = filas(tbl); }
    tramos.forEach((x, i) => {
      const c = celdas(f1[i + 1]);
      setCelda(doc, c[0], fechaTxt(t.fecha));
      setCelda(doc, c[1], x.recorrido || '');
      setCelda(doc, c[2], nn(x.km) !== null ? String(nn(x.km)).replace('.', ',') : (x.km || ''));
      
    });

    // KM TOTALES: ________  ->  total
    const ts = Array.from(doc.getElementsByTagNameNS(W, 't'));
    const iTot = ts.findIndex(n => /KM TOTALES/i.test(n.textContent));
    if (iTot >= 0 && ts[iTot + 1] && /_{3,}/.test(ts[iTot + 1].textContent)) {
      const tot = totalKm(t);
      ts[iTot + 1].textContent = tramos.length ? String(Math.round(tot * 10) / 10).replace('.', ',') + ' km' : '________';
    }
    // Km compartidos / imprevistos: párrafo después de la aclaración
    if ((km.notas || '').trim()) {
      const body = doc.getElementsByTagNameNS(W, 'body')[0];
      const sect = Array.from(body.childNodes).find(n => n.localName === 'sectPr');
      const p = doc.createElementNS(W, 'w:p');
      const r1 = doc.createElementNS(W, 'w:r'); const rp = doc.createElementNS(W, 'w:rPr'); rp.appendChild(doc.createElementNS(W, 'w:b')); r1.appendChild(rp);
      const t1 = doc.createElementNS(W, 'w:t'); t1.setAttribute('xml:space', 'preserve'); t1.textContent = 'Observaciones: '; r1.appendChild(t1);
      const r2 = doc.createElementNS(W, 'w:r'); const t2 = doc.createElementNS(W, 'w:t'); t2.setAttribute('xml:space', 'preserve'); t2.textContent = km.notas.trim(); r2.appendChild(t2);
      p.appendChild(r1); p.appendChild(r2);
      body.insertBefore(p, sect || null);
    }
    zip.file('word/document.xml', new XMLSerializer().serializeToString(doc));
    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  }

  window.MecaKm = { generar, totalKm, tramosValidos, nn };
})();
