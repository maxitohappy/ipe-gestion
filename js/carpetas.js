// Carpetas externas: lee los antecedentes que sube el usuario y revisa las reglas de negocio.
//  - Aplicación: devengo (documentos de cobro) + Mayor Aux (ingresos anticipados del cliente).
//    Los documentos del devengo con saldo se asignan, en orden, al saldo de los IPE del Mayor Aux.
//  - Devolución: informe de deuda + Mayor Aux. Si la deuda del informe es $0, procede la devolución.
// Cada antecedente puede venir en Excel, PDF o imagen; lo que no se lee aquí lo lee Claude (backend).
(function (root, factory) {
  const fmt = typeof require === 'function' ? require('./format.js') : root.IPE.format;
  const api = factory(fmt);
  if (typeof module === 'object' && module.exports) module.exports = api;
  else (root.IPE = root.IPE || {}).carpetas = api;
})(typeof self !== 'undefined' ? self : this, function (fmt) {
  const sinTildes = (s) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '');
  const num = (s) => Number(String(s ?? '').replace(/\./g, '').replace(',', '.')) || 0;
  const rutClave = (rut, dv) => `${String(rut ?? '').replace(/\D/g, '')}-${String(dv ?? '').toUpperCase()}`;
  const clp = (n) => fmt.formatCLP(n);

  /** Archivos que no se leen: temporales de Office y del sistema. */
  function ignorar(nombre) {
    const base = String(nombre).split('/').pop();
    return /^~\$|^\.|^(?:desktop\.ini|thumbs\.db)$/i.test(base);
  }

  /** Formato del archivo según su extensión: excel, pdf, imagen u otro. */
  function formato(nombre) {
    const ext = (String(nombre).match(/\.([a-z0-9]+)$/i) || [, ''])[1].toLowerCase();
    if (['xlsx', 'xlsm', 'xls', 'csv'].includes(ext)) return 'excel';
    if (ext === 'pdf') return 'pdf';
    if (['jpg', 'jpeg', 'png', 'webp', 'gif', 'bmp'].includes(ext)) return 'imagen';
    return 'otro';
  }

  /** "96.755.500-2" o "96755500" + "2" → { rut, dv }. */
  function separarRut(valor, dv) {
    const s = String(valor ?? '').replace(/\s/g, '');
    const m = /^([\d.]+)-([\dkK])$/.exec(s);
    if (m) return { rut: m[1].replace(/\./g, ''), dv: m[2].toUpperCase() };
    return { rut: s.replace(/\D/g, ''), dv: String(dv ?? '').trim().toUpperCase() };
  }

  /** Monto de una celda: número de Excel o texto chileno ("$ 1.234", "-1.234"). */
  const monto = (v) => (typeof v === 'number' ? v : num(String(v ?? '').replace(/[$\s]/g, '')));

  /** Fecha de una celda (Date de Excel o texto) como dd-mm-aaaa. */
  function fechaTexto(v) {
    if (v instanceof Date && !isNaN(v)) return `${String(v.getDate()).padStart(2, '0')}-${String(v.getMonth() + 1).padStart(2, '0')}-${v.getFullYear()}`;
    return String(v ?? '').trim().replace(/\//g, '-');
  }

  // ---------- informe de deuda ----------
  /**
   * Informe de deuda (reporte RAC000INF07). `lineas`: textos en orden de lectura.
   * Devuelve { fecha, cliente, rut, dv, documentos: [{ seccion, unidad, numero, tipo, vencimiento, monto, total }], total, totalLeido }.
   */
  function leerInformeDeuda(lineas) {
    const out = { fecha: '', cliente: '', rut: '', dv: '', documentos: [], total: 0, totalLeido: false };
    let seccion = '';
    let esperaTotal = false;
    for (const l of lineas) {
      const s = String(l).trim();
      let m;
      if ((m = /INFORME DE DEUDA AL\s*(\d{2}\/\d{2}\/\d{4})/i.exec(s))) out.fecha = m[1];
      else if ((m = /^CLIENTE\s+(.+)$/i.exec(s)) && !out.cliente) out.cliente = m[1].trim();
      else if ((m = /^RUT\s+([\d.]+)\s*-\s*([\dkK])\b/i.exec(s)) && !out.rut) { out.rut = m[1].replace(/\./g, ''); out.dv = m[2].toUpperCase(); }
      else if ((m = /^(\d{1,6})\s+(\d+)\s+([A-Z]{1,4})\s+([A-Z]{1,3})\s+(\d{2}-\d{2}-\d{4})\s+([A-Z]{1,3})\s+((?:-?[\d.]+\s*)+)$/.exec(s))) {
        const montos = m[7].trim().split(/\s+/).map(num);
        out.documentos.push({ seccion, unidad: m[1], numero: m[2], tipo: m[3], vencimiento: m[5], monto: montos[0], total: montos[montos.length - 1] });
      } else if (/^TOTAL\b/.test(s)) {
        // "TOTAL Monto ... Total" (los montos vienen en la línea siguiente) o "TOTAL 6.095.381 ... 6.214.333".
        const montos = s.replace(/^TOTAL\b/, '').match(/-?\d[\d.]*/g);
        if (montos) { out.total = num(montos[montos.length - 1]); out.totalLeido = true; esperaTotal = false; }
        else esperaTotal = true;
      } else if (esperaTotal && /^(?:-?[\d.]+\s*)+$/.test(s)) {
        const montos = s.split(/\s+/);
        out.total = num(montos[montos.length - 1]);
        out.totalLeido = true;
        esperaTotal = false;
      } else if (/^[A-ZÁÉÍÓÚÑ ]{8,}$/.test(s) && !/^RESUMEN$/.test(s)) seccion = s;
    }
    if (!out.totalLeido) out.total = out.documentos.reduce((a, d) => a + d.total, 0);
    return out;
  }

  // ---------- devengo ----------
  /** Reporte de devengaciones: [{ rut, dv, razon, docto, numero, emision, vencimiento, devengado, saldo, estado }]. */
  function leerDevengo(lineas) {
    const out = [];
    const re = /^(\d{6,9})\s*-\s*([\dkK])\s+(.+?)\s+([A-Z]{2,4})\s+(\d+)\s+\d+\s+(\d{2}\/\d{2}\/\d{4})\s+(\d{2}\/\d{2}\/\d{4})\s+([\d.]+)\s+[\d.]+\s+[\d.]+\s+[\d.]+\s+([\d.]+)\s+\S+\s+(.+)$/;
    for (const l of lineas) {
      const m = re.exec(String(l).trim());
      if (m) out.push({ rut: m[1], dv: m[2].toUpperCase(), razon: m[3], docto: m[4], numero: m[5], emision: m[6], vencimiento: m[7], devengado: num(m[8]), saldo: num(m[9]), estado: m[10].trim() });
    }
    return out;
  }

  // ---------- tablas de Excel ----------
  const normH = (v) => sinTildes(v).toUpperCase().replace(/[^A-Z0-9]/g, '');
  /** Ubica la fila de encabezados con las columnas pedidas. columnas: { clave: [prefijos normalizados] }. */
  function tabla(aoa, columnas, obligatorias) {
    for (let h = 0; h < Math.min(aoa.length, 40); h++) {
      const fila = (aoa[h] || []).map(normH);
      const idx = {};
      for (const [k, pref] of Object.entries(columnas)) {
        const i = fila.findIndex((c, j) => c && pref.some((p) => c === p || (p.length > 2 && c.startsWith(p))) && !Object.values(idx).includes(j));
        if (i >= 0) idx[k] = i;
      }
      if (obligatorias.every((k) => idx[k] !== undefined)) return { h, idx };
    }
    return null;
  }

  /** RUT del cliente escrito en las primeras filas ("RUT 96.755.500-2", "Cliente: 96755500-2"). */
  function rutEnCabecera(aoa) {
    for (const fila of aoa.slice(0, 15)) {
      const m = /(\d{1,2}\.?\d{3}\.?\d{3})\s*-\s*([\dkK])\b/.exec((fila || []).join(' '));
      if (m) return separarRut(`${m[1]}-${m[2]}`);
    }
    return { rut: '', dv: '' };
  }

  /** Devengo en Excel: [{ rut, dv, razon, docto, numero, emision, vencimiento, devengado, saldo, estado }]. */
  function devengoDesdeAoa(aoa) {
    const t = tabla(aoa, {
      rut: ['RUT', 'CODAUX'], dv: ['DV'], razon: ['RAZONSOCIAL', 'CLIENTE', 'NOMBRE'],
      docto: ['DOCTO', 'TIPODOC', 'TD', 'TIPO', 'DOC'], numero: ['NUMERO', 'NRO', 'FOLIO', 'NDOC', 'N'],
      emision: ['EMISION', 'FECHAEMISION'], vencimiento: ['VENCIMIENTO', 'FECHAVENC', 'VENC'],
      devengado: ['DEVENGADO', 'MONTO'], saldo: ['SALDO'], estado: ['ESTADO'],
    }, ['numero', 'saldo']);
    if (!t) return [];
    const cab = rutEnCabecera(aoa);
    const out = [];
    for (const fila of aoa.slice(t.h + 1)) {
      const get = (k) => (t.idx[k] === undefined ? '' : fila[t.idx[k]]);
      const numero = String(get('numero') ?? '').trim();
      if (!/\d/.test(numero) || /TOTAL/i.test(fila.join(' '))) continue;
      const r = t.idx.rut !== undefined ? separarRut(get('rut'), get('dv')) : cab;
      out.push({
        rut: r.rut, dv: r.dv, razon: String(get('razon') ?? '').trim(), docto: String(get('docto') ?? '').trim().toUpperCase(),
        numero: numero.replace(/\D/g, ''), emision: fechaTexto(get('emision')), vencimiento: fechaTexto(get('vencimiento')),
        devengado: monto(get('devengado')), saldo: monto(get('saldo')), estado: String(get('estado') ?? '').trim(),
      });
    }
    return out;
  }

  /** Informe de deuda en Excel: mismo resultado que leerInformeDeuda. */
  function informeDesdeAoa(aoa) {
    const cab = rutEnCabecera(aoa);
    const out = { fecha: '', cliente: '', rut: cab.rut, dv: cab.dv, documentos: [], total: 0, totalLeido: false };
    const t = tabla(aoa, {
      unidad: ['UNIDAD', 'CF'], numero: ['NUMERO', 'NRO', 'NDOC', 'FOLIO', 'DOCUMENTO'], tipo: ['TIPO', 'TD', 'DOCTO'],
      vencimiento: ['VENCIMIENTO', 'VENC', 'FVCTO', 'VCTO'], monto: ['MONTO'], total: ['TOTAL', 'SALDO', 'DEUDA'],
    }, ['numero']);
    for (const fila of aoa.slice(0, 15)) {
      const s = (fila || []).join(' ');
      const f = /DEUDA AL\s*(\d{2}[/-]\d{2}[/-]\d{4})/i.exec(s);
      if (f) out.fecha = f[1].replace(/-/g, '/');
      const c = /^\s*CLIENTE:?\s+(.+)$/i.exec(s);
      if (c && !out.cliente) out.cliente = c[1].trim();
    }
    if (t) {
      for (const fila of aoa.slice(t.h + 1)) {
        const get = (k) => (t.idx[k] === undefined ? '' : fila[t.idx[k]]);
        const linea = fila.join(' ');
        if (/^\s*TOTAL/i.test(linea)) {
          const montos = fila.map(monto).filter((x, i) => x && String(fila[i]).trim() !== '');
          if (montos.length) { out.total = montos[montos.length - 1]; out.totalLeido = true; }
          continue;
        }
        const numero = String(get('numero') ?? '').replace(/\D/g, '');
        if (!numero) continue;
        const m = monto(get('monto'));
        const tot = t.idx.total !== undefined ? monto(get('total')) : m;
        out.documentos.push({ seccion: '', unidad: String(get('unidad') ?? ''), numero, tipo: String(get('tipo') ?? '').trim().toUpperCase(), vencimiento: fechaTexto(get('vencimiento')), monto: m || tot, total: tot });
      }
    }
    if (!out.totalLeido) out.total = out.documentos.reduce((a, d) => a + d.total, 0);
    out.totalLeido = out.totalLeido || !!t;
    return out;
  }

  // ---------- lo que devuelve Claude ----------
  /** leer_devengo → devengos. */
  function devengoDesdeLectura(datos) {
    return (datos.documentos || []).map((d) => {
      const r = separarRut(d.rut);
      return {
        rut: r.rut, dv: r.dv, razon: d.razon_social || '', docto: String(d.docto || '').toUpperCase(), numero: String(d.numero || '').replace(/\D/g, ''),
        emision: d.emision || '', vencimiento: d.vencimiento || '', devengado: Number(d.devengado) || 0, saldo: Number(d.saldo) || 0, estado: d.estado || '',
      };
    }).filter((d) => d.numero);
  }

  /** leer_informe_deuda → informe. */
  function informeDesdeLectura(datos) {
    const r = separarRut(datos.rut_cliente);
    const documentos = (datos.documentos || []).map((d) => ({
      seccion: '', unidad: d.unidad || '', numero: String(d.numero || '').replace(/\D/g, ''), tipo: d.tipo || '', vencimiento: d.vencimiento || '',
      monto: Number(d.monto) || 0, total: Number(d.total ?? d.monto) || 0,
    }));
    const leido = datos.total_deuda !== null && datos.total_deuda !== undefined;
    return {
      fecha: datos.fecha || '', cliente: datos.cliente || '', rut: r.rut, dv: r.dv, documentos,
      total: leido ? Number(datos.total_deuda) || 0 : documentos.reduce((a, d) => a + d.total, 0), totalLeido: leido,
    };
  }

  /** Encabezados del Mayor Aux en el formato del Excel IPE, para leerlo con parser.parseAoa. */
  const CABECERA_MAYOR = ['C.F.', 'COD. AUX.', 'DV', 'RAZÓN SOCIAL', 'DOC.', 'NRO.', 'TIPO', 'COMPROB.', 'FECHA', 'GLOSA AUXILIAR', 'DEBE', 'HABER', 'SALDO', 'XX'];

  /** leer_mayor → tabla (aoa) con las columnas del Excel IPE. */
  function mayorDesdeLectura(datos) {
    const r = separarRut(datos.rut_cliente);
    const filas = (datos.movimientos || []).filter((m) => String(m.nro || '').trim() || Number(m.saldo)).map((m) => {
      const saldo = Number(m.saldo) || 0;
      const nat = /DEUD/i.test(m.naturaleza || '') ? 'DEUDOR' : /ACRE/i.test(m.naturaleza || '') ? 'ACREEDOR' : (saldo < 0 ? 'DEUDOR' : 'ACREEDOR');
      return [m.cf || '', r.rut, r.dv, datos.razon_social || '', String(m.doc || '').toUpperCase(), String(m.nro || '').trim(), m.tipo || '', m.comprob || '',
        m.fecha || '', m.glosa || '', Number(m.debe) || 0, Number(m.haber) || 0, Math.abs(saldo), nat];
    });
    return [CABECERA_MAYOR, ...filas];
  }

  /** Tabla de Excel como texto (CSV con ;), para que Claude la lea cuando no tiene un formato conocido. */
  function aoaTexto(aoa, max = 400) {
    return aoa.slice(0, max).map((f) => (f || []).map((v) => (v instanceof Date ? fechaTexto(v) : String(v ?? '').replace(/[;\n\r]+/g, ' '))).join(';'))
      .filter((l) => l.replace(/;/g, '').trim()).join('\n');
  }

  // ---------- revisión de reglas ----------
  const nombreDoc = (d) => `${d.docto || d.tipo || ''} ${d.numero}`.trim();

  /**
   * Revisión de una aplicación. exp: { rut, razon, mayores: [nombres], devengos: [...], saldo, rutsDevengo: [claves] }.
   * Devuelve [{ nivel: 'ok'|'aviso'|'error', texto }].
   */
  function revisarAplicacion(exp) {
    const c = [];
    const conSaldo = exp.devengos.filter((d) => d.saldo > 0);
    if (!exp.mayores.length) c.push({ nivel: 'error', texto: 'Falta el Mayor Aux de este cliente.' });
    else c.push({ nivel: 'ok', texto: `Mayor Aux (${exp.mayores.join(', ')}): ingresos anticipados por ${clp(exp.saldo)}.` });
    if (!exp.devengos.length) c.push({ nivel: 'error', texto: 'No hay documentos del devengo para este cliente: sube el devengo con los documentos de cobro.' });
    else if (!conSaldo.length) c.push({ nivel: 'error', texto: 'Los documentos del devengo no tienen saldo por cobrar.' });
    else {
      const total = conSaldo.reduce((s, d) => s + d.saldo, 0);
      c.push({ nivel: 'ok', texto: `Devengo: ${conSaldo.length} documento(s) por cobrar por ${clp(total)} (${conSaldo.slice(0, 6).map((d) => `${nombreDoc(d)} ${clp(d.saldo)}`).join(', ')}${conSaldo.length > 6 ? '…' : ''}).` });
      if (exp.saldo > total) c.push({ nivel: 'aviso', texto: `El saldo del Mayor Aux (${clp(exp.saldo)}) supera los documentos del devengo (${clp(total)}): quedan ${clp(exp.saldo - total)} sin aplicar.` });
      else if (exp.saldo < total) c.push({ nivel: 'aviso', texto: `El saldo del Mayor Aux (${clp(exp.saldo)}) no alcanza para todos los documentos del devengo (${clp(total)}): el último se abona.` });
    }
    const sinSaldo = exp.devengos.filter((d) => !(d.saldo > 0));
    if (sinSaldo.length && conSaldo.length) c.push({ nivel: 'aviso', texto: `Sin saldo en el devengo (no se aplican): ${sinSaldo.map(nombreDoc).join(', ')}.` });
    if (exp.otrosRuts && exp.otrosRuts.length) c.push({ nivel: 'aviso', texto: `El devengo trae documentos de otro RUT (${exp.otrosRuts.join(', ')}): no se usaron.` });
    return c;
  }

  /** Revisión de una devolución: informe de deuda en $0 => procede. exp: { rut, mayores, informes, saldo }. */
  function revisarDevolucion(exp) {
    const c = [];
    const inf = exp.informes[exp.informes.length - 1];
    if (!exp.mayores.length) c.push({ nivel: 'error', texto: 'Falta el Mayor Aux de este cliente.' });
    if (!inf) c.push({ nivel: 'error', texto: 'Falta el informe de deuda de este cliente: no se puede confirmar que proceda la devolución.' });
    else if (!inf.totalLeido && !inf.documentos.length) c.push({ nivel: 'error', texto: 'No se pudo leer el total del informe de deuda: revísalo a mano.' });
    else if (inf.total === 0) c.push({ nivel: 'ok', texto: `Informe de deuda${inf.fecha ? ` al ${inf.fecha}` : ''}: sin deuda (total $0). Procede la devolución.` });
    else {
      const docs = inf.documentos.slice(0, 6).map((d) => `${nombreDoc(d)} ${clp(d.total)}`).join(', ');
      c.push({ nivel: 'error', texto: `No procede la devolución: el informe de deuda${inf.fecha ? ` al ${inf.fecha}` : ''} registra deuda por ${clp(inf.total)}${docs ? ` (${docs}${inf.documentos.length > 6 ? '…' : ''})` : ''}. Evalúa aplicar el saldo a la deuda.` });
    }
    if (inf && inf.rut && exp.rut && rutClave(inf.rut, inf.dv) !== exp.rut) c.push({ nivel: 'error', texto: `El informe de deuda es de otro RUT (${fmt.formatRut(inf.rut, inf.dv)}).` });
    if (exp.mayores.length) c.push({ nivel: 'ok', texto: `Mayor Aux (${exp.mayores.join(', ')}): saldo a devolver ${clp(exp.saldo)}.` });
    return c;
  }

  /** Veredicto según las revisiones: { clase, texto }. */
  function veredicto(tipo, checks) {
    const error = checks.some((c) => c.nivel === 'error');
    const aviso = checks.some((c) => c.nivel === 'aviso');
    if (tipo === 'devolver') {
      if (checks.some((c) => c.nivel === 'error' && /No procede/.test(c.texto))) return { clase: 'error', texto: 'No procede la devolución' };
      if (error) return { clase: 'error', texto: 'Faltan antecedentes' };
      return { clase: aviso ? 'aviso' : 'ok', texto: aviso ? 'Procede devolución · revisar avisos' : 'Procede devolución' };
    }
    if (error) return { clase: 'error', texto: 'Faltan antecedentes' };
    return { clase: aviso ? 'aviso' : 'ok', texto: aviso ? 'Lista para aplicar · revisar avisos' : 'Lista para aplicar' };
  }

  return {
    ignorar, formato, separarRut, leerInformeDeuda, leerDevengo, devengoDesdeAoa, informeDesdeAoa,
    devengoDesdeLectura, informeDesdeLectura, mayorDesdeLectura, aoaTexto, CABECERA_MAYOR,
    revisarAplicacion, revisarDevolucion, veredicto, rutClave,
  };
});
