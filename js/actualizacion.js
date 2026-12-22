// Actualización de "Gestión realizada": copia la gestión desde el Excel actualizado de un responsable
// al Excel IPE del mes, solo en los registros de ese responsable, sin tocar el resto del libro.
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else (root.IPE = root.IPE || {}).actualizacion = api;
})(typeof self !== 'undefined' ? self : this, function () {
  const norm = (v) => String(v ?? '').replace(/\s+/g, ' ').trim().toUpperCase();
  /** Nombre comparable: sin tildes, mayúsculas y espacios simples ("Fabián " = "FABIAN"). */
  const normNombre = (v) => norm(v).normalize('NFD').replace(/[̀-ͯ]/g, '');
  /** Cliente comparable: sin tildes, puntuación ni espacios ("Soc. Ltda" = "SOC LTDA"). */
  const normCliente = (v) => normNombre(v).replace(/[^A-Z0-9]/g, '');
  /** Un registro se identifica por RUT (COD. AUX.), cliente (RAZÓN SOCIAL), DOC. y NRO. */
  const clave = (r) => `${norm(r.rut)}|${normCliente(r.razon)}|${norm(r.doc)}|${norm(r.nro)}`;
  const texto = (v) => (v === null || v === undefined ? '' : String(v));

  /** Responsables de una lista de registros, de más a menos frecuente (sin repetir ni vacíos). */
  function responsables(rows) {
    const cuenta = new Map();
    for (const r of rows) {
      const n = String(r.responsable ?? '').trim();
      if (!n) continue;
      const k = normNombre(n);
      const e = cuenta.get(k) || { nombre: n, n: 0 };
      e.n++;
      cuenta.set(k, e);
    }
    return [...cuenta.values()].sort((a, b) => b.n - a.n || a.nombre.localeCompare(b.nombre));
  }

  /**
   * Empareja los registros del responsable en el Excel por actualizar (destino) con el Excel actualizado
   * (origen) por RUT (COD. AUX.) + cliente (RAZÓN SOCIAL) + DOC. + NRO. Si el mismo documento aparece en varias filas, desempata el
   * N° de comprobante. Cada registro trae `gestionTexto` (texto original de la celda) y `fila`.
   * Devuelve { cambios, iguales, sinPar, ambiguos, vacios, total }.
   */
  function emparejar(destino, origen, responsable) {
    const porClave = new Map();
    for (const r of origen) {
      const k = clave(r);
      if (!porClave.has(k)) porClave.set(k, []);
      porClave.get(k).push(r);
    }
    const quien = normNombre(responsable);
    const res = { cambios: [], iguales: [], sinPar: [], ambiguos: [], vacios: [], total: 0 };
    for (const d of destino) {
      if (normNombre(d.responsable) !== quien) continue;
      res.total++;
      const cands = porClave.get(clave(d)) || [];
      if (!cands.length) { res.sinPar.push(d); continue; }
      let par = cands.length === 1 ? cands[0] : null;
      if (!par) {
        const mismoComprob = cands.filter((c) => norm(c.comprob) === norm(d.comprob));
        const grupo = mismoComprob.length ? mismoComprob : cands;
        if (mismoComprob.length === 1 || new Set(grupo.map((c) => norm(c.gestionTexto))).size === 1) par = grupo[0];
      }
      if (!par) { res.ambiguos.push(d); continue; }
      const nuevo = texto(par.gestionTexto).trim();
      const item = { destino: d, origen: par, antes: texto(d.gestionTexto), nuevo };
      if (!nuevo) res.vacios.push(item);
      else if (norm(nuevo) === norm(d.gestionTexto)) res.iguales.push(item);
      else res.cambios.push(item);
    }
    return res;
  }

  /**
   * Registros de una hoja leída con SheetJS, con su fila real en Excel y el texto original de la gestión:
   * la columna "Gestión realizada durante el mes …" o, en planillas anteriores, "Gestión realizada". aoa: sheet_to_json(..., { header: 1, blankrows: true }); parsed: parser.parseAoa(aoa);
   * inicio: { fila, col } = primera fila y columna del rango de la hoja (base 0, de XLSX.utils.decode_range).
   */
  function registros(aoa, parsed, inicio = { fila: 0, col: 0 }) {
    const g = parsed.columnas.gestionMes ?? parsed.columnas.gestion;
    if (g === undefined) throw new Error('La hoja no tiene la columna "Gestión realizada durante el mes …".');
    return {
      col: colLetras(inicio.col + g + 1),
      titulo: String(((aoa[parsed.filaEncabezado] || [])[g]) ?? '').replace(/\s+/g, ' ').trim(),
      rows: parsed.rows.map((r) => ({ ...r, fila: inicio.fila + r.fila, gestionTexto: texto((aoa[r.fila - 1] || [])[g]) })),
    };
  }

  // ---------- escritura en el .xlsx (XML de la hoja) ----------
  function colNum(letras) {
    let n = 0;
    for (const ch of letras) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }
  function colLetras(n) {
    let s = '';
    for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    return s;
  }
  const escXml = (s) => s
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

  function celdaInline(ref, estilo, valor) {
    return `<c r="${ref}"${estilo} t="inlineStr"><is><t xml:space="preserve">${escXml(valor)}</t></is></c>`;
  }

  /** Reemplaza (o agrega) una celda dentro del XML de una fila, conservando su estilo. */
  function ponerCelda(rowXml, col, fila, valor) {
    const ref = `${col}${fila}`;
    const abre = rowXml.match(/^<row\b[^>]*?(\/?)>/);
    if (abre[1] === '/') { // fila sin celdas: <row .../>
      return `${abre[0].slice(0, -2)}>${celdaInline(ref, '', valor)}</row>`;
    }
    const celdas = /<c\b[^>]*?\br="([A-Z]+)\d+"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;
    let m;
    while ((m = celdas.exec(rowXml))) {
      const n = colNum(m[1]);
      if (m[1] === col) {
        const estilo = (m[0].match(/^<c\b[^>]*?(\ss="\d+")/) || [, ''])[1];
        return rowXml.slice(0, m.index) + celdaInline(ref, estilo, valor) + rowXml.slice(m.index + m[0].length);
      }
      if (n > colNum(col)) return rowXml.slice(0, m.index) + celdaInline(ref, '', valor) + rowXml.slice(m.index);
    }
    const fin = rowXml.lastIndexOf('</row>');
    return rowXml.slice(0, fin) + celdaInline(ref, '', valor) + rowXml.slice(fin);
  }

  /**
   * Escribe los textos en el XML de una hoja. cambios: [{ fila, col: 'S', valor }].
   * Devuelve { xml, escritas, faltantes } (faltantes: filas que no existen en la hoja).
   */
  function escribirCeldas(xml, cambios) {
    const porFila = new Map(cambios.map((c) => [Number(c.fila), c]));
    let escritas = 0;
    const out = xml.replace(/<row\b[^>]*?\br="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g, (row, n) => {
      const c = porFila.get(Number(n));
      if (!c) return row;
      porFila.delete(Number(n));
      escritas++;
      return ponerCelda(row, c.col, c.fila, c.valor);
    });
    return { xml: out, escritas, faltantes: [...porFila.keys()] };
  }

  /** Ruta interna (xl/worksheets/sheetN.xml) de una hoja a partir de workbook.xml y su .rels. */
  function rutaHoja(workbookXml, relsXml, nombre) {
    const unesc = (s) => s.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
    const hojas = [...workbookXml.matchAll(/<sheet\b[^>]*>/g)].map((m) => ({
      nombre: unesc((m[0].match(/\bname="([^"]*)"/) || [])[1] || ''),
      rid: (m[0].match(/\br:id="([^"]*)"/) || [])[1],
    }));
    const hoja = hojas.find((h) => h.nombre === nombre);
    if (!hoja) throw new Error(`No se encontró la hoja "${nombre}" en el libro.`);
    const rel = [...relsXml.matchAll(/<Relationship\b[^>]*>/g)].map((m) => m[0])
      .find((r) => (r.match(/\bId="([^"]*)"/) || [])[1] === hoja.rid);
    const target = rel && (rel.match(/\bTarget="([^"]*)"/) || [])[1];
    if (!target) throw new Error(`No se encontró el archivo interno de la hoja "${nombre}".`);
    return target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\//, '')}`;
  }

  return { emparejar, responsables, registros, escribirCeldas, rutaHoja, colLetras, colNum, normNombre };
});
