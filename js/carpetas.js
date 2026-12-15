// Carpetas externas: identifica y lee los antecedentes de una carpeta de aplicación o devolución
// (Mayor Aux, informe de deuda, correos, devengos, memos y oficios) y revisa las reglas de negocio:
//  - Aplicación: el correo en que el cliente autoriza la aplicación (prioridad 1).
//  - Devolución: Mayor Aux e informe de deuda; si la deuda es 0, procede la devolución (prioridad 1).
//  - Los demás antecedentes complementan y advierten (prioridad 2).
(function (root, factory) {
  const fmt = typeof require === 'function' ? require('./format.js') : root.IPE.format;
  const api = factory(fmt);
  if (typeof module === 'object' && module.exports) module.exports = api;
  else (root.IPE = root.IPE || {}).carpetas = api;
})(typeof self !== 'undefined' ? self : this, function (fmt) {
  const sinTildes = (s) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '');
  const num = (s) => Number(String(s ?? '').replace(/\./g, '').replace(',', '.')) || 0;
  const rutClave = (rut, dv) => `${String(rut ?? '').replace(/\D/g, '')}-${String(dv ?? '').toUpperCase()}`;
  const esDgac = (correo) => /@(?:[\w-]+\.)*dgac\.(?:gob\.)?cl$/i.test(String(correo ?? '').trim());

  // ---------- clasificación ----------
  const EXT = (nombre) => (String(nombre).match(/\.([a-z0-9]+)$/i) || [, ''])[1].toLowerCase();

  /** Archivos que no se leen: temporales de Office y del sistema. */
  function ignorar(nombre) {
    const base = String(nombre).split('/').pop();
    return /^~\$|^\.|^(?:desktop\.ini|thumbs\.db)$/i.test(base);
  }

  /**
   * Tipo de antecedente según el nombre y el texto (si se pudo leer): mayor, informe, devengo, correo,
   * memo, oficio, imagen u otro. Los Excel se reconocen aparte (por sus columnas).
   */
  function clasificar(nombre, texto) {
    const ext = EXT(nombre);
    if (['jpg', 'jpeg', 'png', 'webp', 'gif', 'bmp'].includes(ext)) return 'imagen';
    const t = sinTildes(texto || '').toUpperCase();
    const n = sinTildes(String(nombre).split('/').pop()).toUpperCase();
    if (t) {
      if (/INFORME DE DEUDA/.test(t)) return 'informe';
      if (/DEVENGACIONES/.test(t)) return 'devengo';
      if (/M\s?E\s?M\s?O\s?R\s?A\s?N\s?D\s?O/.test(t)) return 'memo';
      if (/OF\.\s*\(O\)|SOLICITA EFECTUAR DEVOLUCION/.test(t)) return 'oficio';
      if (/ESCRIBIO:|WROTE:|\bPARA:|\bDE:.*@|\bASUNTO:|\b\d+ MENSAJES?\b/.test(t) && /@/.test(t)) return 'correo';
      if (/@/.test(t) && /AUTORIZ|DATOS BANCARIOS|CUENTA CORRIENTE|CUENTA VISTA/.test(t)) return 'correo';
    }
    if (/INFORME.*DEUDA/.test(n)) return 'informe';
    if (/DEVENGO/.test(n)) return 'devengo';
    if (/\bMEMO/.test(n)) return 'memo';
    if (/\bOF(ICIO)?\b|\bOF\./.test(n)) return 'oficio';
    if (/CORREO|MAIL/.test(n)) return 'correo';
    return 'otro';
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

  // ---------- memo ya emitido ----------
  /** Memorándum de aplicación (Word o PDF): número, fecha, si está firmado y su tabla de aplicaciones. */
  function leerMemo(lineas) {
    const texto = lineas.join('\n');
    const m = /M\s?E\s?M\s?O\s?R\s?A\s?N\s?D\s?O\s*N[°º]\s*([\d/]+)/i.exec(texto);
    const f = /Santiago,\s*(\d{1,2} de \w+ de \d{4})/i.exec(texto);
    const aplicaciones = [];
    for (const l of lineas) {
      const a = /^([A-Z]{2,4})\s+(\d+)\s+\$\s?([\d.]+)\s+((?:Pagar|Abonar)\s+.+?)\s+\$\s?([\d.]+)$/i.exec(String(l).trim());
      if (a) aplicaciones.push({ doc: a[1], nro: a[2], monto: num(a[3]), docto: a[4], montoAplicar: num(a[5]) });
    }
    return { numero: m ? m[1] : '', fecha: f ? f[1] : '', firmado: /FIRMA ELECTR[OÓ]NICA/i.test(texto), aplicaciones };
  }

  // ---------- datos bancarios en texto (correos u oficios) ----------
  const TIPOS = [
    [/CUENTA\s+CORRIENTE|\bCTA\.?\s*CTE\b/, 'Cuenta Corriente'],
    [/CUENTA\s+VISTA|CHEQUERA ELECTRONICA/, 'Cuenta Vista'],
    [/CUENTA\s+DE\s+AHORROS?|\bAHORRO\b/, 'Cuenta de Ahorro'],
    [/CUENTA\s+RUT\b/, 'Cuenta RUT'],
  ];

  /** Busca banco, tipo y número de cuenta y correos del cliente. Los campos no encontrados quedan vacíos. */
  function leerBancoTexto(texto) {
    const t = String(texto ?? '');
    const T = sinTildes(t).toUpperCase();
    const tipo = (TIPOS.find(([re]) => re.test(T)) || [null, ''])[1];
    let numero = '';
    const mNum = /(?:NUMERO\s+DE\s+(?:LA\s+)?CUENTA|N[°ºO.]*\s*(?:DE\s+)?CUENTA|CUENTA(?:\s+(?:CORRIENTE|VISTA|DE\s+AHORROS?|RUT))?\s*(?:N[°ºO.]*|#|NUMERO)?)\s*:?\s*([0-9][0-9.\- ]{2,}[0-9])/.exec(T);
    if (mNum) numero = mNum[1].replace(/[\s.]/g, '');
    let banco = '';
    const mBanco = /\bBANCO\s*:\s*([^\n]+)/i.exec(t) || /\bBANCO\s+((?:DE\s+)?[A-Za-zÁÉÍÓÚáéíóúÑñ]+(?:\s+[A-Za-zÁÉÍÓÚáéíóúÑñ]+)?)/i.exec(t);
    if (mBanco) banco = mBanco[1].trim().replace(/[.,;]+$/, '');
    const correos = [...new Set((t.match(/[\w.+-]+@[\w-]+(?:\.[\w-]+)+/g) || []).map((c) => c.toLowerCase()).filter((c) => !esDgac(c)))];
    return { tipoCuenta: tipo, numeroCuenta: numero, banco, correos };
  }

  /** Oficio de devolución: datos del bloque "Datos para devolución" (y el correo de referencia). */
  function leerOficio(texto) {
    const t = String(texto ?? '');
    const i = t.search(/Datos para devoluci[oó]n/i);
    const bloque = i >= 0 ? t.slice(i) : t;
    const b = leerBancoTexto(bloque.replace(/Saluda a Ud[\s\S]*$/i, ''));
    const ref = /REF\.?\s*:\s*([^\n]+)/i.exec(t);
    return { ...b, referencia: ref ? ref[1].trim() : '' };
  }

  // ---------- correos ----------
  const ES_CABECERA_PIE = (s) => /^https?:\/\//i.test(s) || /^\d{1,2}\/\d{1,2}\/\d{2,4},?\s+\d{1,2}:\d{2}/.test(s);
  const CORREO_RE = /[\w.+-]+@[\w-]+(?:\.[\w-]+)+/;

  /**
   * Divide un correo impreso (hilo de Gmail u Outlook) en mensajes, del más reciente al más antiguo.
   * `entradas`: [{ texto } | { imagen }] en orden de lectura. Devuelve [{ nombre, correo, fecha, lineas, imagenes }].
   */
  function mensajes(entradas) {
    const lista = [];
    let actual = null;
    const nuevo = (nombre, correo, fecha) => { actual = { nombre: nombre.trim(), correo: correo.toLowerCase(), fecha: fecha.trim(), lineas: [], imagenes: [] }; lista.push(actual); };
    for (const e of entradas) {
      if (e.imagen !== undefined) { if (actual) actual.imagenes.push(e.imagen); continue; }
      const s = String(e.texto ?? '').trim();
      if (!s || ES_CABECERA_PIE(s) || (actual && /^(?:Para|To|CC|CCO|Bcc|Cc|Asunto|Subject):/i.test(s))) continue;
      const correo = (s.match(CORREO_RE) || [''])[0];
      let m;
      if (correo && (m = /^(?:El|On)\s+(.+?),\s*([^,]*?)\s*[(<]+\s*[\w.+-]+@[^)>]+[)>]+\)?\s*(?:escribi[oó]|wrote)\s*:?$/i.exec(s))) nuevo(m[2], correo, m[1]);
      else if (correo && (m = /^(.+?)\s*<[^>]+>\s+(\d{1,2}\s+de\s+\w+\s+de\s+\d{4}.*)$/i.exec(s))) nuevo(m[1], correo, m[2]);
      else if (correo && (m = /^De:\s*(.+?)\s*[<[(]/i.exec(s))) nuevo(m[1], correo, '');
      else if (actual) actual.lineas.push(s);
    }
    return lista;
  }

  const montoEn = (s) => {
    const m = /\$\s?(\d{1,3}(?:\.\d{3})+|\d+)/.exec(s);
    return m ? num(m[1]) : null;
  };

  /**
   * Revisión de un correo de aplicación: el mensaje más reciente en que el cliente (no DGAC) autoriza la
   * aplicación, el monto autorizado, y la solicitud que responde, con su saldo informado y sus imágenes
   * (la tabla de documentos por pagar).
   */
  function revisarCorreoAplicacion(lista) {
    const out = { autorizacion: null, solicitud: null, rechazo: null, instruccion: null, imagenes: [] };
    lista.forEach((msg, i) => {
      const cuerpo = msg.lineas.join(' ');
      const plano = sinTildes(cuerpo).toUpperCase();
      if (esDgac(msg.correo)) {
        if (!out.instruccion && /GESTIONAR\s+(?:EL\s+)?MEMO\s+DE\s+APLICACION/.test(plano)) out.instruccion = { ...msg, frase: frase(cuerpo, /memo de aplicaci/i) };
        return;
      }
      if (!out.rechazo && /NO\s+(?:LO\s+)?AUTORIZ|NO\s+ACEPT|PREFERIMOS\s+(?:LA\s+)?DEVOLUCION|SOLICIT\w*\s+(?:LA\s+)?DEVOLUCION/.test(plano)) out.rechazo = { ...msg, frase: frase(cuerpo, /no\s+(?:lo\s+)?autoriz|no\s+acept|devoluci/i) };
      if (out.autorizacion || !/\bAUTORIZ(?:O|AMOS|A|ADO)\b|\bACEPT(?:O|AMOS)\b|\bDE ACUERDO\b|\bPROCEDAN\b/.test(plano) || /NO\s+(?:LO\s+)?AUTORIZ/.test(plano)) return;
      const f = frase(cuerpo, /autoriz|acept|de acuerdo|procedan/i);
      out.autorizacion = { ...msg, indice: i, frase: f, monto: montoEn(f) };
    });
    if (out.autorizacion) {
      const i = out.autorizacion.indice;
      out.solicitud = lista.slice(i + 1).find((m) => esDgac(m.correo)) || null;
      if (out.solicitud) {
        const cuerpo = out.solicitud.lineas.join(' ');
        const s = /saldo a favor de \$\s?([\d.]+)/i.exec(cuerpo);
        out.solicitud = { ...out.solicitud, saldo: s ? num(s[1]) : null };
      }
      // Imágenes: las del mensaje del cliente y, después, las de la solicitud que responde.
      // Se descartan logos y firmas: la tabla de documentos es una imagen grande.
      out.imagenes = [...out.autorizacion.imagenes, ...(out.solicitud ? out.solicitud.imagenes : [])].filter((im) => !im.ancho || (im.ancho >= 150 && im.alto >= 60));
    }
    return out;
  }

  /** Oración de `texto` que contiene `re`. */
  function frase(texto, re) {
    const partes = String(texto).split(/(?<=[.!?])\s+/);
    return (partes.find((p) => re.test(p)) || '').trim();
  }

  // ---------- revisión de reglas ----------
  const clp = (n) => fmt.formatCLP(n);
  const nombreDoc = (d) => `${d.tipo} ${d.numero}`.trim();

  /**
   * Revisión de una carpeta de aplicación. `exp`: { correos: [revisión], informes: [...], devengos: [...], memos: [...] }.
   * `saldo`: saldo de los IPE del Mayor Aux. Devuelve [{ nivel: 'ok'|'aviso'|'error', texto }].
   */
  function revisarAplicacion(exp, saldo) {
    const c = [];
    const conAut = exp.correos.find((r) => r.autorizacion);
    if (!exp.correos.length && !(exp.imagenes && exp.imagenes.length)) c.push({ nivel: 'error', texto: 'No hay correo del cliente: falta la autorización de la aplicación (prioridad 1).' });
    else if (conAut) {
      const a = conAut.autorizacion;
      c.push({ nivel: 'ok', texto: `El cliente autoriza la aplicación: «${a.frase}» — ${a.nombre} <${a.correo}>${a.fecha ? `, ${a.fecha}` : ''}.` });
      if (a.monto !== null && a.monto !== saldo) c.push({ nivel: 'aviso', texto: `El correo autoriza ${clp(a.monto)} y el saldo de los IPE del Mayor Aux es ${clp(saldo)} (diferencia ${clp(Math.abs(a.monto - saldo))}).` });
      if (conAut.instruccion) c.push({ nivel: 'ok', texto: `Instrucción interna: «${conAut.instruccion.frase}» — ${conAut.instruccion.nombre}${conAut.instruccion.fecha ? `, ${conAut.instruccion.fecha}` : ''}.` });
    } else if (exp.correos.length) c.push({ nivel: 'error', texto: 'Los correos de la carpeta no contienen una autorización del cliente para aplicar el saldo (prioridad 1).' });
    else c.push({ nivel: 'aviso', texto: 'La autorización se revisará en las imágenes de la carpeta.' });
    const rechazo = exp.correos.find((r) => r.rechazo);
    if (rechazo) c.push({ nivel: 'aviso', texto: `Revisa: el cliente también escribió «${rechazo.rechazo.frase}».` });
    revisarComplementos(exp, c, saldo);
    return c;
  }

  /** Revisión de una carpeta de devolución: informe de deuda en 0 => procede (prioridad 1). */
  function revisarDevolucion(exp, saldo, rut) {
    const c = [];
    const inf = exp.informes[exp.informes.length - 1];
    if (!inf) c.push({ nivel: 'error', texto: 'Falta el informe de deuda: no se puede confirmar que proceda la devolución (prioridad 1).' });
    else if (inf.total === 0) c.push({ nivel: 'ok', texto: `Informe de deuda al ${inf.fecha || '—'}: sin deuda (total $0). Procede la devolución.` });
    else {
      const docs = inf.documentos.slice(0, 6).map((d) => `${nombreDoc(d)} ${clp(d.total)}`).join(', ');
      c.push({ nivel: 'error', texto: `No procede la devolución: el informe de deuda al ${inf.fecha || '—'} registra deuda por ${clp(inf.total)}${docs ? ` (${docs}${inf.documentos.length > 6 ? '…' : ''})` : ''}. Evalúa aplicar el saldo a la deuda.` });
    }
    if (inf && rut && inf.rut && rutClave(inf.rut, inf.dv) !== rut) c.push({ nivel: 'error', texto: `El informe de deuda es de otro RUT (${fmt.formatRut(inf.rut, inf.dv)}).` });
    c.push({ nivel: 'ok', texto: `Mayor Aux: saldo a devolver ${clp(saldo)}.` });
    revisarComplementos(exp, c, saldo);
    return c;
  }

  function revisarComplementos(exp, c, saldo) {
    for (const d of exp.devengos || []) c.push({ nivel: 'ok', texto: `Devengo ${d.docto} ${d.numero}: saldo ${clp(d.saldo)}, ${d.estado.toLowerCase()} (vence ${d.vencimiento}).` });
    const vistos = new Set();
    for (const m of exp.memos || []) {
      const base = String(m.archivo || '').replace(/\.[^.]+$/, '').toUpperCase();
      if (!m.numero && vistos.has(base)) continue;
      vistos.add(base);
      const nombre = m.numero ? `el memorándum N° ${m.numero}${m.fecha ? ` del ${m.fecha}` : ''}` : `un memo (${m.archivo})`;
      c.push({ nivel: 'aviso', texto: `La carpeta ya incluye ${nombre}${m.firmado ? ', firmado' : ''}: revisa que la aplicación no se haya emitido antes.` });
    }
    for (const o of exp.oficios || []) c.push({ nivel: 'aviso', texto: `La carpeta ya incluye un oficio de devolución (${o.archivo}): revisa que no se haya emitido antes.` });
    if (exp.informes && exp.informes.length && exp.tipo === 'aplicar') {
      const inf = exp.informes[exp.informes.length - 1];
      c.push({ nivel: 'ok', texto: `Informe de deuda al ${inf.fecha || '—'}: ${inf.documentos.length} documento(s) pendiente(s) por ${clp(inf.total)}.` });
    }
    void saldo;
  }

  /**
   * Revisa los documentos a aplicar contra el informe de deuda y los devengos (prioridad 2).
   * `docs`: [{ tipo, numero, monto }]. Devuelve avisos.
   */
  function verificarDocumentos(docs, informes, devengos) {
    const a = [];
    const inf = informes[informes.length - 1];
    const pendientes = [];
    for (const d of docs) {
      const n = String(d.numero ?? '').trim();
      if (!n) continue;
      const enInf = inf ? inf.documentos.find((x) => x.numero === n) : null;
      if (inf && !enInf) a.push({ nivel: 'aviso', texto: `${nombreDoc(d)} no aparece en el informe de deuda al ${inf.fecha}: puede estar pagado.` });
      else if (enInf && Number(d.monto) > 0 && enInf.monto !== Number(d.monto)) a.push({ nivel: 'aviso', texto: `${nombreDoc(d)}: el correo indica ${clp(d.monto)} y el informe de deuda ${clp(enInf.monto)}.` });
      else if (enInf) pendientes.push(nombreDoc(d));
      const dev = devengos.find((x) => x.numero === n);
      if (dev && Number(d.monto) > 0 && dev.saldo < Number(d.monto) && !/ABONAR/i.test(d.docto || '')) a.push({ nivel: 'aviso', texto: `${nombreDoc(d)}: el devengo tiene saldo ${clp(dev.saldo)}.` });
    }
    if (pendientes.length) a.unshift({ nivel: 'ok', texto: pendientes.length === docs.length ? `Los ${pendientes.length} documento(s) del correo siguen pendientes en el informe de deuda al ${inf.fecha}.` : `Siguen pendientes en el informe de deuda: ${pendientes.join(', ')}.` });
    return a;
  }

  /**
   * Veredicto de la carpeta según sus revisiones: { clase, texto }.
   */
  function veredicto(tipo, checks) {
    const error = checks.some((c) => c.nivel === 'error');
    const aviso = checks.some((c) => c.nivel === 'aviso');
    if (tipo === 'devolver') {
      const noProcede = checks.some((c) => c.nivel === 'error' && /No procede/.test(c.texto));
      if (noProcede) return { clase: 'error', texto: 'No procede la devolución' };
      if (error) return { clase: 'error', texto: 'Faltan antecedentes' };
      return { clase: aviso ? 'aviso' : 'ok', texto: aviso ? 'Procede devolución · revisar avisos' : 'Procede devolución' };
    }
    if (error) return { clase: 'error', texto: 'Falta la autorización del cliente' };
    return { clase: aviso ? 'aviso' : 'ok', texto: aviso ? 'Lista para aplicar · revisar avisos' : 'Lista para aplicar' };
  }

  /** Carpeta (ruta) a la que pertenece un archivo: la de su padre, o '' si se subió suelto. */
  function carpetaDe(ruta) {
    const partes = String(ruta ?? '').split('/').filter(Boolean);
    return partes.length > 1 ? partes.slice(0, -1).join('/') : '';
  }

  return {
    ignorar, clasificar, leerInformeDeuda, leerDevengo, leerMemo, leerBancoTexto, leerOficio,
    mensajes, revisarCorreoAplicacion, revisarAplicacion, revisarDevolucion, verificarDocumentos, veredicto,
    carpetaDe, rutClave, esDgac,
  };
});
