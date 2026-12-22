// Interfaz: carga del Excel, pestañas, documentos Word (memos y devoluciones) e historiales.
(function () {
  const { format: fmt, parser, memo, devoluciones, resumen, movimientos, extraccion, lectura, actualizacion, pdfTexto, carpetas } = window.IPE;
  const $ = (id) => document.getElementById(id);
  const CONFIG_KEY = 'ipe-config';
  const HIST_KEY = 'ipe-historial';
  const HIST_DEV_KEY = 'ipe-historial-devoluciones';
  const BANCOS_KEY = 'ipe-datos-bancarios';
  const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

  const state = { rowsBase: [], rows: [], memoGroups: [], devGroups: [], historial: [], historialDev: [], bancos: {}, plantillas: {} };

  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const clp = (n) => fmt.formatCLP(n);
  const hoyISO = (d = new Date()) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  const BANDERAS = { roja: 'Ingreso de años anteriores', amarilla: 'Ingreso del 1er semestre del año en curso', verde: 'Ingreso del 2º semestre del año en curso' };
  const flagHtml = (fecha) => {
    const b = fmt.bandera(fecha);
    return b ? `<span class="flag ${b}" title="${BANDERAS[b]}" role="img" aria-label="Bandera ${b}: ${BANDERAS[b]}"></span>` : '';
  };

  // ---------- configuración e historiales (se guardan en este navegador) ----------
  function readStore(key, fallback) {
    try { return JSON.parse(localStorage.getItem(key)) ?? fallback; } catch (e) { return fallback; }
  }
  function writeStore(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); return true; } catch (e) { return false; }
  }
  function loadConfig() {
    const cfg = readStore(CONFIG_KEY, {});
    $('cfg-fecha').value = hoyISO();
  }
  function saveConfig() {
    writeStore(CONFIG_KEY, {});
  }
  function docOpts() {
    const [y, m, d] = $('cfg-fecha').value.split('-').map(Number);
    return { fecha: y ? new Date(y, m - 1, d) : new Date() };
  }
  function loadHistoriales() {
    const h = readStore(HIST_KEY, []);
    const hd = readStore(HIST_DEV_KEY, []);
    state.historial = Array.isArray(h) ? h : [];
    state.historialDev = Array.isArray(hd) ? hd : [];
    const bancos = readStore(BANCOS_KEY, {});
    state.bancos = bancos && typeof bancos === 'object' && !Array.isArray(bancos) ? bancos : {};
  }
  function saveHistoriales() {
    const ok = writeStore(HIST_KEY, state.historial) && writeStore(HIST_DEV_KEY, state.historialDev) && writeStore(BANCOS_KEY, state.bancos);
    if (!ok) alert('No se pudo guardar el historial en este navegador. Descarga un respaldo para no perderlo.');
  }

  // ---------- carga del Excel ----------
  const MSG_LEYENDO = 'Leyendo el Excel… (los libros con muchas hojas pueden tardar unos segundos)';
  const pausa = () => new Promise((r) => setTimeout(r, 50)); // deja que el navegador muestre el mensaje

  /** Lee un libro: revisa las primeras filas de cada hoja y ordena las hojas con estructura IPE. */
  async function leerLibro(file) {
    const buf = await file.arrayBuffer();
    const cabeceras = XLSX.read(buf, { cellDates: true, sheetRows: 30 });
    const hojas = cabeceras.SheetNames.map((nombre) => ({
      nombre,
      inicio: XLSX.utils.sheet_to_json(cabeceras.Sheets[nombre], { header: 1, raw: true, defval: '' }),
    }));
    const { elegida, candidatas, evaluadas } = parser.elegirHoja(hojas);
    if (!elegida) {
      const detalle = evaluadas.map((h) => `"${h.nombre}" (faltan: ${h.faltan.join(', ')})`).join('; ');
      throw new Error(`Ninguna hoja del Excel "${file.name}" tiene la estructura IPE. Hojas revisadas: ${detalle}.`);
    }
    return { buf, nombreArchivo: file.name, elegida, candidatas, hojas, cache: {} };
  }

  /** Lectura completa de una sola hoja (los libros pueden traer hojas con más de un millón de filas). */
  function leerHoja(libro, nombre) {
    if (!libro.cache[nombre]) {
      const wb = XLSX.read(libro.buf, { cellDates: true, dense: true, sheets: nombre });
      libro.cache[nombre] = XLSX.utils.sheet_to_json(wb.Sheets[nombre], { header: 1, raw: true, defval: '', blankrows: false });
    }
    return libro.cache[nombre];
  }

  function mostrarError(err) {
    console.error(err);
    $('estado-carga').innerHTML = `<span style="color:var(--danger)">${esc(err.message)}</span>`;
  }

  async function handleFile(file) {
    if (!file || !confirmarReemplazo('mensual')) return;
    state.responsable = undefined;
    $('estado-carga').textContent = MSG_LEYENDO;
    await pausa();
    try {
      state.libro = await leerLibro(file);
      cargarHoja(state.libro.elegida.nombre);
    } catch (err) {
      $('selector-hoja').hidden = true;
      $('aviso-estado').hidden = true;
      $('info-copia').hidden = true;
      mostrarError(err);
    }
  }

  function cargarHoja(nombre) {
    const parsed = parser.parseAoa(leerHoja(state.libro, nombre));
    state.hoja = nombre;
    state.parsed = parsed;
    state.copia = null;
    // Archivo u hoja nueva: no se arrastran ediciones de la anterior.
    state.memoGroups = [];
    state.devGroups = [];
    $('estado-carga').innerHTML = `<span class="ok">✔</span> ${esc(state.libro.nombreArchivo)} — hoja "${esc(nombre)}", ${parsed.rows.length} registros.`;
    $('sel-hoja').innerHTML = state.libro.candidatas.map((h) =>
      `<option value="${esc(h.nombre)}" ${h.nombre === nombre ? 'selected' : ''}>${esc(h.nombre)}${h.tieneEstado ? '' : ' (sin MI GESTION)'}</option>`).join('');
    $('selector-hoja').hidden = state.libro.candidatas.length < 2;
    usarFilas(parsed.rows, parsed.tieneEstado);
  }

  /** Copia MI GESTION y TIPO DE IPE desde el Excel de otro mes (el que sí tiene esas columnas). */
  async function copiarApuntes(file) {
    if (!file) return;
    const previo = $('estado-carga').innerHTML;
    $('estado-carga').textContent = MSG_LEYENDO;
    await pausa();
    try {
      const libro = await leerLibro(file);
      const hoja = libro.candidatas.find((h) => h.tieneEstado);
      if (!hoja) throw new Error(`"${file.name}" no tiene la columna MI GESTION: elige el Excel del mes anterior en que la completaste.`);
      const origen = parser.parseAoa(leerHoja(libro, hoja.nombre)).rows;
      const res = parser.copiarEstados(state.parsed.rows, origen);
      state.copia = { archivo: file.name, hoja: hoja.nombre, ...res };
      $('estado-carga').innerHTML = previo;
      usarFilas(res.rows, true);
    } catch (err) {
      mostrarError(err);
    }
  }

  /** contexto: 'mensual' (Excel del mes) o 'carpeta-aplicar' / 'carpeta-devolver' (Carpetas externas). */
  function usarFilas(rowsBase, tieneEstado, contexto = 'mensual') {
    if (contexto === 'mensual' && state.contexto && state.contexto !== 'mensual') limpiarCarpetas();
    state.contexto = contexto;
    if (contexto === 'mensual') state.carpeta = null;
    state.rowsBase = rowsBase;
    // Un mismo IPE con movimientos DEUDOR y ACREEDOR se muestra como un solo registro con el saldo neto.
    state.rows = parser.vigentes(parser.consolidar(rowsBase));
    if (contexto === 'mensual') {
      prepararResponsables(rowsBase);
      const quien = actualizacion.normNombre(state.responsable);
      if (quien) state.rows = state.rows.filter((r) => actualizacion.normNombre(r.responsable) === quien);
    } else $('cfg-resp-wrap').hidden = true;
    state.tieneEstado = tieneEstado;
    reconstruir();

    $('aviso-estado').hidden = tieneEstado;
    $('info-copia').hidden = !state.copia;
    if (state.copia) {
      const c = state.copia;
      $('info-copia-texto').innerHTML =
        `Se copiaron <b>MI GESTION</b> y <b>TIPO DE IPE</b> de <b>${c.exactos + c.porDocumento}</b> de ${rowsBase.length} registros desde "${esc(c.archivo)}" ` +
        `(${c.exactos} con el mismo comprobante y ${c.porDocumento} por documento). <b>${c.sinCoincidencia}</b> registros son nuevos y quedan sin estado.`;
    }
    renderTodo();
    mostrarContexto(Navegacion.actual());
  }

  /** Selector "Responsable de los casos": por defecto el de la actualización o Yanina (si está en el Excel). */
  function prepararResponsables(rowsBase) {
    const lista = actualizacion.responsables(rowsBase);
    const buscar = (n) => n && lista.find((r) => actualizacion.normNombre(r.nombre) === actualizacion.normNombre(n));
    if (state.responsable === undefined || (state.responsable && !buscar(state.responsable))) {
      state.responsable = (buscar(state.respPreferido) || buscar(RESPONSABLE_DEFECTO) || { nombre: '' }).nombre;
    }
    $('cfg-resp').innerHTML = `<option value="">Todos (${rowsBase.length})</option>` + lista.map((r) =>
      `<option value="${esc(r.nombre)}" ${r.nombre === state.responsable ? 'selected' : ''}>${esc(r.nombre)} (${r.n})</option>`).join('');
    $('cfg-resp-wrap').hidden = !lista.length;
  }

  function reconstruir() {
    const idx = movimientos.indice(state.historial, state.historialDev);
    state.memoGroups = conservarEdiciones(memo.buildGroups(state.rows, idx), state.memoGroups, ['incluir', 'aplicaciones']);
    state.devGroups = conservarEdiciones(devoluciones.buildGroups(state.rows, idx), state.devGroups, ['incluir', 'montoDevolver']);
  }

  /**
   * Al recalcular (por ejemplo, después de descargar un anexo) se conserva lo que el usuario ya escribió en las
   * demás tarjetas: aplicaciones, montos, casillas y datos bancarios. Si una empresa tiene dos anexos (año en
   * curso y años anteriores) y uno no tiene datos bancarios, toma los del otro.
   */
  const conDatos = (b) => b && (b.numeroCuenta || b.banco || b.correos);
  function conservarEdiciones(nuevos, anteriores, campos) {
    const filas = new Map();
    const grupos = new Map();
    const bancoPorRut = new Map();
    for (const g of anteriores) {
      grupos.set(g.key, g);
      if (conDatos(g.banco)) bancoPorRut.set(`${g.rut}-${g.dv}`, g.banco);
      for (const r of g.rows) filas.set(`${g.key}|${r.key}`, r);
    }
    for (const g of nuevos) {
      const previo = grupos.get(g.key);
      if (previo) {
        g.lectura = previo.lectura;
        g.bancoDecision = previo.bancoDecision;
      }
      if (g.banco) {
        const propio = previo && conDatos(previo.banco) ? previo.banco : bancoPorRut.get(`${g.rut}-${g.dv}`);
        if (propio) g.banco = { ...propio };
      }
      g.rows = g.rows.map((r) => {
        const v = filas.get(`${g.key}|${r.key}`);
        if (!v || v.saldoInicial !== r.saldoInicial) return r;
        const copia = { ...r };
        for (const k of campos) copia[k] = v[k];
        return copia;
      });
    }
    return nuevos;
  }

  function renderTodo() {
    renderResumen();
    renderMemos();
    renderDevoluciones();
    renderHistorial();
    renderHistorialDev();
  }

  /** Descarga la hoja de trabajo con TIPO DE IPE (B) y MI GESTION (C), para seguir trabajando en Excel. */
  function descargarHojaTrabajo() {
    const aoa = leerHoja(state.libro, state.hoja);
    const { filaEncabezado: h, columnas } = state.parsed;
    const porFila = new Map(state.rowsBase.map((r) => [r.fila, r]));
    const campos = [{ k: 'tipoIpe', titulo: 'TIPO DE IPE' }, { k: 'estado', titulo: 'MI GESTION' }];
    const faltan = campos.filter((c) => columnas[c.k] === undefined);
    const valor = (i, c) => (i === h ? c.titulo : i > h ? (porFila.get(i + 1)?.[c.k] ?? '') : '');
    const salida = aoa.map((fila, i) => {
      const f = [...fila];
      for (const c of campos) if (columnas[c.k] !== undefined && i >= h) f[columnas[c.k]] = valor(i, c);
      f.splice(1, 0, ...faltan.map((c) => valor(i, c)));
      return f;
    });
    const mover = (c) => (c < 1 ? c : c + faltan.length);
    if (columnas.naturaleza !== undefined && !String(salida[h][mover(columnas.naturaleza)] ?? '').trim()) salida[h][mover(columnas.naturaleza)] = 'XX';
    const ws = XLSX.utils.aoa_to_sheet(salida, { cellDates: true, dateNF: 'dd-mm-yyyy' });
    for (const k of ['debe', 'haber', 'saldo']) {
      if (columnas[k] === undefined) continue;
      for (let r = h + 1; r < salida.length; r++) {
        const cell = ws[XLSX.utils.encode_cell({ r, c: mover(columnas[k]) })];
        if (cell && cell.t === 'n') cell.z = '"$" #,##0';
      }
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, state.hoja.trim().slice(0, 31) || 'IPE');
    const base = state.libro.nombreArchivo.replace(/\.xls[xm]?$/i, '').replace(/[.\s]+$/, '');
    XLSX.writeFile(wb, `${base} - hoja de trabajo.xlsx`);
  }

  // ---------- resumen ----------
  function renderResumen() {
    const r = resumen.compute(state.rows, state.memoGroups, state.devGroups);
    state.listado = r.listado;
    const kpis = [
      ['Empresas (total, por razón social)', r.empresasTotal],
      ['Empresas en Memos (APLICAR)', r.empresasMemos],
      ['Empresas en Devoluciones', r.empresasDevoluciones],
      ["Empresas pendientes (por RUT)", r.empresasPendientes],
    ];
    $('kpis').innerHTML = kpis.map(([l, v]) => `<div class="kpi"><div class="l">${esc(l)}</div><div class="v">${esc(v)}</div></div>`).join('');
    renderListado();
  }

  function renderListado() {
    const fb = $('filtro-bandera').value;
    const q = $('buscar').value.trim().toLowerCase();
    const lista = (state.listado || []).filter((r) => (!fb || r.bandera === fb)
      && (!q || `${r.razon} ${r.rutFmt} ${r.rut} ${r.doc} ${r.nro}`.toLowerCase().includes(q)));
    $('listado').innerHTML = lista.length
      ? `<table><thead><tr><th class="n">N°</th><th>${esc(state.parsed?.tituloGestionMes || 'MI GESTION')}</th><th>Categoría</th><th>Empresa</th><th>RUT</th><th>Doc.</th><th>Nro.</th><th>Fecha</th><th class="n">Saldo</th></tr></thead><tbody>
        ${lista.map((r, i) => `<tr class="${r.naturaleza === 'DEUDOR' ? 'deudor' : ''}">
          <td class="n">${i + 1}</td><td>${esc(r.estado)}</td><td>${flagHtml(r.fecha)}</td><td>${esc(r.razon)}</td>
          <td class="nowrap">${esc(r.rutFmt)}</td><td>${esc(r.doc)}</td><td>${esc(r.nro)}</td>
          <td class="nowrap">${esc(fmt.fechaCorta(r.fecha))}</td>
          <td class="n">${clp(r.saldo)}${r.consolidado ? `<div class="prev" title="Saldo acreedor menos saldo deudor del mismo IPE">neto: ${clp(r.consolidado.acreedor)} − ${clp(r.consolidado.deudor)}</div>` : ''}</td></tr>`).join('')}
        </tbody></table>`
      : '<p class="muted">No hay ingresos anticipados de empresas pendientes con ese filtro.</p>';
  }

  // ---------- piezas comunes de memos y devoluciones ----------
  /** TIPO DE IPE tal como viene en la planilla (no editable). */
  function tipoHtml(r) {
    if (!r.tipoIpe) return '<span class="muted">vacío</span>';
    const aviso = r.glosaId ? '' : '<div class="prev">no está en las glosas: el Word usa la justificación del Excel</div>';
    return `${esc(r.tipoIpe)}${aviso}`;
  }

  const netoHtml = (r) => (r.consolidado ? `<div class="prev">neto: ${clp(r.consolidado.acreedor)} − ${clp(r.consolidado.deudor)}</div>` : '');

  /** Buscador por RUT o empresa: oculta las tarjetas que no coinciden. */
  function filtrarTarjetas(contenedor, grupos, q, campo) {
    const t = q.trim().toLowerCase();
    const digitos = t.replace(/[^0-9k]/g, '');
    const lista = $(contenedor);
    // Al ocultar tarjetas la página se acorta y el navegador sube la vista. Se mantiene un alto mínimo
    // mientras hay búsqueda y se conserva la posición del buscador en pantalla.
    const antes = campo ? campo.getBoundingClientRect().top : null;
    lista.style.minHeight = t ? `${window.innerHeight}px` : '';
    let visibles = 0;
    document.querySelectorAll(`#${contenedor} [data-g]`).forEach((card) => {
      const g = state[grupos][Number(card.dataset.g)];
      const rut = `${g.rut}${g.dv}`.toLowerCase();
      const ok = !t || g.razon.toLowerCase().includes(t) || g.rutFmt.toLowerCase().includes(t) || (digitos.length >= 3 && rut.includes(digitos));
      card.hidden = !ok;
      if (ok) visibles += 1;
    });
    if (campo) window.scrollBy(0, campo.getBoundingClientRect().top - antes);
    return visibles;
  }

  function alertError(err) {
    console.error(err);
    const detalle = err.properties && err.properties.errors ? err.properties.errors.map((e) => e.properties.explanation).join('\n') : '';
    alert(`No se pudo generar el documento: ${err.message}\n${detalle}`);
  }

  // Las plantillas vienen incrustadas en js/plantilla.js: funcionan en línea y abriendo index.html sin internet.
  function plantilla(nombre) {
    if (!state.plantillas[nombre]) {
      const b64 = window.IPE[nombre];
      if (!b64) throw new Error('No se encontró la plantilla Word (js/plantilla.js).');
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      state.plantillas[nombre] = bytes.buffer;
    }
    return state.plantillas[nombre];
  }
  // Formato del anexo según el período de los IPE: año en curso o años anteriores.
  const PLANTILLAS = {
    aplicacion: { actual: 'plantillaAplicacionActual', anterior: 'plantillaAplicacionAnterior' },
    devolucion: { actual: 'plantillaDevolucionActual', anterior: 'plantillaDevolucionAnterior' },
  };
  const renderMemo = (data) => memo.render(plantilla(PLANTILLAS.aplicacion[data.periodo === 'anterior' ? 'anterior' : 'actual']), data, PizZip, window.docxtemplater);
  const renderDevolucion = (data) => devoluciones.render(plantilla(PLANTILLAS.devolucion[data.periodo === 'anterior' ? 'anterior' : 'actual']), data, PizZip, window.docxtemplater);
  const periodoHtml = (g) => (g.periodo === 'anterior'
    ? '<span class="periodo anterior">Formato años anteriores</span>'
    : '<span class="periodo actual">Formato año en curso</span>');

  // ---------- lectura de imágenes de correos ----------
  const claveRut = (g) => `${g.rut}-${g.dv}`;

  function botonImagenHtml(texto) {
    return `<button class="secondary" data-img>${texto}</button><input type="file" data-img-input accept="image/*" hidden aria-label="${texto}">`;
  }

  /** Resultado de la última lectura de la tarjeta: la imagen, para comparar, y lo que hay que revisar. */
  function lecturaHtml(g) {
    const l = g.lectura;
    if (!l) return '<div class="lectura" data-lectura></div>';
    return `<div class="lectura" data-lectura>
        ${l.imagen ? `<details><summary>${esc(l.resumen)} Revisa los datos antes de descargar. <b>Ver imagen</b></summary><img src="${l.imagen}" alt="Imagen del correo leída"></details>` : `<p>${esc(l.resumen)} Revisa los datos antes de descargar.</p>`}
        ${l.avisos.length ? `<ul class="warnings">${l.avisos.map((a) => `<li>${esc(a)}</li>`).join('')}</ul>` : ''}
      </div>`;
  }

  /**
   * Muestra "Leyendo…" mientras dura la lectura y bloquea los botones de imagen y de descarga: un Word descargado
   * antes de que termine saldría sin los datos de la imagen.
   */
  async function conLectura(aviso, botones, fn) {
    const lista = [...botones].filter((b) => !b.disabled);
    lista.forEach((b) => { b.disabled = true; });
    aviso.classList.remove('neg');
    aviso.textContent = 'Leyendo la imagen con Claude… espera unos segundos para descargar el Word.';
    try {
      await fn();
      aviso.textContent = '';
    } catch (err) {
      console.error(err);
      aviso.classList.add('neg');
      aviso.textContent = `No se pudo leer la imagen: ${err.message}`;
    } finally {
      lista.forEach((b) => { b.disabled = false; });
    }
  }

  /** Reparte los documentos leídos en los IPE incluidos de las tarjetas del cliente. Devuelve false si el usuario cancela. */
  function aplicarDocumentos(destinos, l, imagen) {
    const filas = destinos.flatMap((g) => g.rows.filter((r) => r.incluir).map((r) => ({ g, r })));
    const leidos = l.documentos || [];
    const conDocumentos = filas.some(({ r }) => r.aplicaciones.some((a) => a.docto || a.monto));
    if (leidos.length && conDocumentos && !confirm('Este cliente ya tiene documentos a aplicar. ¿Reemplazarlos por los de la imagen?')) return false;
    const { aplicaciones, sinCubrir } = extraccion.asignar(filas.map(({ g, r }) => ({ saldo: r.saldoInicial, periodo: g.periodo })), leidos);
    if (leidos.length) filas.forEach(({ r }, i) => { r.aplicaciones = aplicaciones[i]; });
    const saldo = filas.reduce((s, { r }) => s + r.saldoInicial, 0);
    const avisos = extraccion.avisosDocumentos(l, destinos[0], saldo, sinCubrir, clp);
    const n = (l.documentos || []).length;
    destinos.forEach((g, i) => { g.lectura = { imagen, resumen: `Se leyeron ${n} documento(s) del correo.`, avisos: i ? [] : avisos }; });
    return true;
  }

  /** Lee un correo con documentos a aplicar. Sin tarjeta (`gi`), identifica al cliente por lo que dice el correo. */
  async function leerDocumentos(file, gi) {
    const propia = gi === undefined ? null : state.memoGroups[gi];
    const aviso = propia ? document.querySelector(`#memos [data-g="${gi}"] [data-lectura]`) : $('lectura-memos');
    await conLectura(aviso, document.querySelectorAll('#tab-memos [data-img], #tab-memos [data-download], #btn-img-memos, #btn-zip'), async () => {
      const { datos, imagen } = await lectura.leer('leer_documentos', file);
      const delCliente = extraccion.gruposDelCliente(datos, state.memoGroups);
      if (!propia && !delCliente.length) {
        const quien = [datos.razon_social, datos.rut_cliente].filter(Boolean).join(', RUT ');
        throw new Error(quien ? `no hay memos pendientes de ${quien}.` : 'la imagen no indica el cliente. Busca al cliente y usa el botón "Leer correo (imagen)" de su tarjeta.');
      }
      const destinos = propia && !delCliente.includes(propia) ? [propia] : delCliente;
      const aplicado = aplicarDocumentos(destinos, datos, imagen);
      if (aplicado) $('buscar-memos').value = '';
      renderMemos();
      if (!aplicado) return;
      document.querySelector(`#memos [data-g="${state.memoGroups.indexOf(destinos[0])}"]`).scrollIntoView({ block: 'start' });
    });
  }

  /** Lee un correo con datos bancarios y los lleva a las tarjetas del mismo RUT. */
  async function leerBanco(file, gi) {
    const g = state.devGroups[gi];
    const card = document.querySelector(`#devoluciones [data-g="${gi}"]`);
    await conLectura(card.querySelector('[data-lectura]'), document.querySelectorAll('#tab-devoluciones [data-img], #tab-devoluciones [data-download], #btn-zip-dev'), async () => {
      const { datos, imagen } = await lectura.leer('leer_banco', file);
      state.devGroups.filter((o) => claveRut(o) === claveRut(g)).forEach((o) => {
        o.banco = extraccion.aplicarBanco(o.banco, datos);
        o.bancoDecision = 'imagen';
      });
      g.lectura = { imagen, resumen: 'Datos bancarios leídos del correo.', avisos: extraccion.avisosBanco(datos, g) };
      renderDevoluciones();
    });
  }

  /** Datos bancarios verificados por el usuario: se guardan por RUT al generar el Word. */
  function recordarBanco(g) {
    if (!g.banco.numeroCuenta) return;
    state.bancos[claveRut(g)] = { ...g.banco, razon: g.razon, fecha: hoyISO() };
  }

  /** Tras generar el Word, el saldo pendiente del cliente vuelve a pedir confirmación de los datos guardados. */
  function pedirConfirmacionBanco(generados) {
    const ruts = new Set(generados.filter((g) => state.bancos[claveRut(g)]).map(claveRut));
    state.devGroups.filter((o) => ruts.has(claveRut(o))).forEach((o) => {
      o.banco = { tipoCuenta: devoluciones.TIPOS_CUENTA[0], numeroCuenta: '', banco: '', bancoOtro: '', correos: '' };
      o.bancoDecision = undefined;
      o.lectura = undefined;
    });
  }

  function textoBanco(b) {
    const banco = b.banco === 'Otro' ? b.bancoOtro : b.banco;
    return [`${b.tipoCuenta} N° ${b.numeroCuenta}`, banco, b.correos && b.correos.split('\n').join(', ')].filter(Boolean).join(' · ');
  }

  /** Mensaje de confirmación cuando el cliente ya registra datos bancarios y la tarjeta aún no tiene. */
  function bancoGuardadoHtml(g) {
    const guardado = state.bancos[claveRut(g)];
    if (!guardado || conDatos(g.banco) || g.bancoDecision) return '';
    return `<div class="banco-guardado">
        <span>Este cliente registra los siguientes datos bancarios: <b>${esc(textoBanco(guardado))}</b>. ¿Confirma?</span>
        <span class="actions"><button class="primary" data-banco-si>Sí</button> <button class="secondary" data-banco-no>No</button></span>
      </div>`;
  }

  function decidirBanco(g, gi, confirma) {
    const guardado = state.bancos[claveRut(g)];
    state.devGroups.filter((o) => claveRut(o) === claveRut(g)).forEach((o) => {
      if (confirma) {
        const { tipoCuenta, numeroCuenta, banco, bancoOtro, correos } = guardado;
        o.banco = { tipoCuenta, numeroCuenta, banco, bancoOtro, correos };
      }
      o.bancoDecision = confirma ? 'si' : 'no';
    });
    renderDevoluciones();
    if (!confirma) document.querySelector(`#devoluciones [data-g="${gi}"] [data-img-input]`).click();
  }

  // ---------- memos ----------
  function renderMemos() {
    const groups = state.memoGroups;
    $('n-memos').textContent = groups.length;
    $('memos-resumen').textContent = `${groups.length} empresa(s) con IPE pendientes de aplicación.`;
    $('btn-zip').disabled = !groups.length;
    $('memos').innerHTML = groups.map((g, gi) => memoCardHtml(g, gi)).join('') || '<p class="muted">No hay memos pendientes.</p>';
    groups.forEach((g, gi) => refreshMemo(gi));
    filtrarTarjetas('memos', 'memoGroups', $('buscar-memos').value);
  }

  function montoInput(v) {
    return v === '' || v === null || v === undefined ? '' : fmt.miles(Number(v));
  }

  function memoCardHtml(g, gi) {
    return `
      <div class="card" data-g="${gi}">
        <div class="memo-head">
          <h3>${esc(g.razon)} <span class="muted">· RUT ${esc(g.rutFmt)}</span> ${periodoHtml(g)}</h3>
          <span class="actions">${botonImagenHtml('Leer correo (imagen)')} <button class="secondary" data-download="${gi}">Descargar Word</button></span>
        </div>
        ${carpetaHtml(g)}
        ${lecturaHtml(g)}
        <div class="scroll">
        <table>
          <thead><tr><th>Incluir</th><th>Categoría</th><th>Doc.</th><th>Nro.</th><th>Fecha</th><th class="n">Saldo pendiente</th><th>TIPO DE IPE</th><th>Documentos a aplicar · monto · saldo que queda</th><th class="n">Saldo final</th></tr></thead>
          <tbody>
            ${g.rows.map((r, ri) => `
              <tr>
                <td><input type="checkbox" data-f="incluir" data-r="${ri}" ${r.incluir ? 'checked' : ''} aria-label="Incluir ${esc(r.doc)} ${esc(r.nro)}"></td>
                <td>${flagHtml(r.fecha)}</td>
                <td>${esc(r.doc)}</td><td>${esc(r.nro)}</td><td class="nowrap">${esc(fmt.fechaCorta(r.fecha))}</td>
                <td class="n">${clp(r.saldoInicial)}${netoHtml(r)}</td>
                <td>${tipoHtml(r)}</td>
                <td class="apls">
                  ${r.aplicaciones.map((a, ai) => `
                    <div class="apl">
                      <input type="text" data-f="docto" data-r="${ri}" data-a="${ai}" value="${esc(a.docto)}" placeholder="Pagar FEE …" aria-label="Documento a aplicar">
                      <input type="text" data-f="monto" data-r="${ri}" data-a="${ai}" value="${esc(montoInput(a.monto))}" placeholder="Monto" aria-label="Monto a aplicar" inputmode="numeric">
                      <span class="rest" data-rest="${ri}-${ai}"></span>
                      <button class="icon" data-del="${ri}-${ai}" title="Quitar" aria-label="Quitar aplicación">×</button>
                    </div>`).join('')}
                  <button class="link" data-add="${ri}">+ Agregar documento</button>
                </td>
                <td class="n" data-final="${ri}"></td>
              </tr>`).join('')}
          </tbody>
        </table>
        </div>
        <div class="preview" data-preview="${gi}"></div>
        <ul class="warnings" data-warn="${gi}"></ul>
      </div>`;
  }

  /** Actualiza saldos, vista previa y advertencias sin redibujar los campos (no se pierde el foco). */
  function refreshMemo(gi) {
    const g = state.memoGroups[gi];
    const card = document.querySelector(`#memos [data-g="${gi}"]`);
    g.rows.forEach((r, ri) => {
      const { pasos, remanente } = memo.calcular(r);
      pasos.forEach((p, ai) => {
        const el = card.querySelector(`[data-rest="${ri}-${ai}"]`);
        el.textContent = `queda ${clp(p.saldoDespues)}`;
        el.classList.toggle('neg', p.saldoDespues < 0);
      });
      const fin = card.querySelector(`[data-final="${ri}"]`);
      fin.textContent = clp(remanente);
      fin.classList.toggle('neg', remanente < 0);
    });
    const data = memo.memoData(g, docOpts());
    const notas = data.notas.map((n) => `Nota: La diferencia del IPE ${esc(n.doc)} ${esc(n.nro)} por ${esc(n.remanente)}. - mantener en la cuenta…`).join('<br>');
    card.querySelector(`[data-preview="${gi}"]`).innerHTML =
      `<div><b>Filas en la tabla del anexo:</b> ${data.items.length}</div>${notas ? `<div>${notas}</div>` : ''}`;
    card.querySelector(`[data-warn="${gi}"]`).innerHTML = memo.warnings(g).map((w) => `<li>${esc(w)}</li>`).join('');
  }

  function registrarMemos(entries) {
    state.historial.push(...entries);
    saveHistoriales();
    reconstruir();
    renderTodo();
  }

  async function downloadMemo(gi) {
    const g = state.memoGroups[gi];
    if (!g.rows.some((r) => r.incluir)) return alert('Selecciona al menos un documento.');
    try {
      const opts = docOpts();
      const data = memo.memoData(g, opts);
      saveAs(renderMemo(data).generate({ type: 'blob', mimeType: DOCX_MIME }), memo.fileName(g, opts.fecha));
      registrarMemos([memo.historialEntry(g, data, new Date(), opts)]);
    } catch (err) { alertError(err); }
  }

  async function downloadMemos() {
    try {
      const out = new PizZip();
      const entries = [];
      const ahora = new Date();
      const opts = docOpts();
      for (const g of state.memoGroups) {
        if (!g.rows.some((r) => r.incluir)) continue;
        const data = memo.memoData(g, opts);
        out.file(memo.fileName(g, opts.fecha), renderMemo(data).generate({ type: 'uint8array' }));
        entries.push(memo.historialEntry(g, data, ahora, opts));
      }
      if (!entries.length) return;
      saveAs(out.generate({ type: 'blob' }), `Memos_IPE_${$('cfg-fecha').value}.zip`);
      registrarMemos(entries);
    } catch (err) { alertError(err); }
  }

  // ---------- devoluciones ----------
  function renderDevoluciones() {
    const groups = state.devGroups;
    $('n-dev').textContent = groups.length;
    $('dev-resumen').textContent = `${groups.length} empresa(s) con IPE pendientes de devolución.`;
    $('btn-zip-dev').disabled = !groups.length;
    $('devoluciones').innerHTML = groups.map((g, gi) => devCardHtml(g, gi)).join('') || '<p class="muted">No hay devoluciones pendientes.</p>';
    groups.forEach((g, gi) => refreshDev(gi));
    filtrarTarjetas('devoluciones', 'devGroups', $('buscar-dev').value);
  }

  function devCardHtml(g, gi) {
    const b = g.banco;
    return `
      <div class="card" data-g="${gi}">
        <div class="memo-head">
          <h3>${esc(g.razon)} <span class="muted">· RUT ${esc(g.rutFmt)}</span> ${periodoHtml(g)}</h3>
          <span class="actions">${botonImagenHtml('Leer datos bancarios (imagen)')} <button class="secondary" data-download="${gi}">Descargar Word</button></span>
        </div>
        ${carpetaHtml(g)}
        ${bancoGuardadoHtml(g)}
        ${lecturaHtml(g)}
        <div class="scroll">
        <table>
          <thead><tr><th>Incluir</th><th>Categoría</th><th>C.F.</th><th>Tipo docto.</th><th>Fecha</th><th class="n">Saldo pendiente</th><th>Monto a devolver</th><th>TIPO DE IPE</th></tr></thead>
          <tbody>
            ${g.rows.map((r, ri) => `
              <tr>
                <td><input type="checkbox" data-f="incluir" data-r="${ri}" ${r.incluir ? 'checked' : ''} aria-label="Incluir ${esc(r.doc)} ${esc(r.nro)}"></td>
                <td>${flagHtml(r.fecha)}</td>
                <td>${esc(r.cf)}</td><td>${esc(r.doc)} ${esc(r.nro)}</td><td class="nowrap">${esc(fmt.fechaCorta(r.fecha))}</td>
                <td class="n">${clp(r.saldoInicial)}${netoHtml(r)}</td>
                <td><input type="text" class="monto" data-f="montoDevolver" data-r="${ri}" value="${esc(montoInput(r.montoDevolver))}" inputmode="numeric" aria-label="Monto a devolver"><div class="prev" data-rest="${ri}"></div></td>
                <td>${tipoHtml(r)}</td>
              </tr>`).join('')}
          </tbody>
        </table>
        </div>
        <div class="form banco">
          <label>Tipo de cuenta<select data-b="tipoCuenta">${devoluciones.TIPOS_CUENTA.map((t) => `<option ${t === b.tipoCuenta ? 'selected' : ''}>${t}</option>`).join('')}</select></label>
          <label>Número de cuenta<input type="text" data-b="numeroCuenta" value="${esc(b.numeroCuenta)}"></label>
          <label>Banco<select data-b="banco"><option value="">Selecciona el banco</option>${devoluciones.BANCOS.map((n) => `<option ${n === b.banco ? 'selected' : ''}>${esc(n)}</option>`).join('')}<option ${b.banco === 'Otro' ? 'selected' : ''}>Otro</option></select>
            <input type="text" data-b="bancoOtro" value="${esc(b.bancoOtro)}" placeholder="Nombre del banco" aria-label="Nombre del banco" ${b.banco === 'Otro' ? '' : 'hidden'}></label>
          <label class="ancho">Correos electrónicos (uno por línea)<textarea data-b="correos" rows="2">${esc(b.correos)}</textarea></label>
        </div>
        <div class="preview" data-preview="${gi}"></div>
        <ul class="warnings" data-warn="${gi}"></ul>
      </div>`;
  }

  function refreshDev(gi) {
    const g = state.devGroups[gi];
    const card = document.querySelector(`#devoluciones [data-g="${gi}"]`);
    g.rows.forEach((r, ri) => {
      const queda = r.saldoInicial - (Number(r.montoDevolver) || 0);
      const el = card.querySelector(`[data-rest="${ri}"]`);
      el.textContent = queda ? `queda pendiente ${clp(queda)}` : 'devolución total';
      el.classList.toggle('neg', queda < 0);
    });
    const data = devoluciones.devolucionData(g, docOpts());
    card.querySelector(`[data-preview="${gi}"]`).innerHTML =
      `<div><b>Monto de devolución:</b> ${esc(data.monto_total)}</div>`;
    card.querySelector(`[data-warn="${gi}"]`).innerHTML = devoluciones.warnings(g).map((w) => `<li>${esc(w)}</li>`).join('');
  }

  function registrarDevoluciones(entries) {
    state.historialDev.push(...entries);
    saveHistoriales();
    reconstruir();
    renderTodo();
  }

  async function downloadDev(gi) {
    const g = state.devGroups[gi];
    if (!g.rows.some((r) => r.incluir)) return alert('Selecciona al menos un documento.');
    try {
      const opts = docOpts();
      const data = devoluciones.devolucionData(g, opts);
      saveAs(renderDevolucion(data).generate({ type: 'blob', mimeType: DOCX_MIME }), devoluciones.fileName(g, opts.fecha));
      recordarBanco(g);
      const entrada = devoluciones.historialEntry(g, data, new Date(), opts);
      pedirConfirmacionBanco([g]);
      registrarDevoluciones([entrada]);
    } catch (err) { alertError(err); }
  }

  async function downloadDevs() {
    try {
      const out = new PizZip();
      const entries = [];
      const generados = [];
      const ahora = new Date();
      const opts = docOpts();
      for (const g of state.devGroups) {
        if (!g.rows.some((r) => r.incluir)) continue;
        const data = devoluciones.devolucionData(g, opts);
        out.file(devoluciones.fileName(g, opts.fecha), renderDevolucion(data).generate({ type: 'uint8array' }));
        entries.push(devoluciones.historialEntry(g, data, ahora, opts));
        recordarBanco(g);
        generados.push(g);
      }
      if (!entries.length) return;
      saveAs(out.generate({ type: 'blob' }), `Devoluciones_IPE_${$('cfg-fecha').value}.zip`);
      pedirConfirmacionBanco(generados);
      registrarDevoluciones(entries);
    } catch (err) { alertError(err); }
  }

  // ---------- historiales ----------
  function tablaHistorial(lista, columnaMonto, montoDoc) {
    return `<table><thead><tr><th>Generado</th><th>Fecha</th><th>Empresa</th><th>RUT</th><th>Documentos (${columnaMonto} / queda pendiente)</th><th></th></tr></thead><tbody>
      ${lista.map((e) => `<tr>
        <td>${esc(new Date(e.generado).toLocaleString('es-CL'))}</td>
        <td class="nowrap">${esc(e.fechaCompleta || e.fechaMemo || e.fechaDocumento)}</td>
        <td>${esc(e.empresa)}</td><td class="nowrap">${esc(e.rut)}</td>
        <td>${e.documentos.map((d) => `<b>${esc(d.doc)} ${esc(d.nro)}</b>: ${clp(montoDoc(d))} / ${clp(d.remanente)}`).join('<br>')}</td>
        <td><div class="actions">
          <button class="link" data-redl="${esc(e.id)}">Descargar de nuevo</button>
          <button class="link" data-undo="${esc(e.id)}">Volver a pendientes</button>
        </div></td></tr>`).join('')}
      </tbody></table>`;
  }

  const ordenar = (lista) => [...lista].sort((a, b) => b.generado.localeCompare(a.generado));

  function renderHistorial() {
    const h = ordenar(state.historial);
    $('n-hist').textContent = h.length;
    $('hist-resumen').textContent = `${h.length} memo(s) generados.`;
    $('historial').innerHTML = h.length ? tablaHistorial(h, 'aplicado', (d) => d.aplicado) : '<p class="muted">Aún no se han generado memos.</p>';
  }

  function renderHistorialDev() {
    const h = ordenar(state.historialDev);
    $('n-hist-dev').textContent = h.length;
    $('hist-dev-resumen').textContent = `${h.length} devolución(es) generadas.`;
    $('historial-dev').innerHTML = h.length ? tablaHistorial(h, 'devuelto', (d) => d.devuelto) : '<p class="muted">Aún no se han generado devoluciones.</p>';
  }

  function eventosHistorial(contenedor, lista, nombre) {
    $(contenedor).addEventListener('click', (ev) => {
      const t = ev.target.closest('button');
      if (!t) return;
      const e = state[lista].find((x) => x.id === (t.dataset.redl || t.dataset.undo));
      if (!e) return;
      if (t.dataset.redl) {
        try {
          const zip = e.tipo === 'devolucion' ? renderDevolucion(e.data) : renderMemo(e.data);
          saveAs(zip.generate({ type: 'blob', mimeType: DOCX_MIME }), e.archivo);
        } catch (err) { alertError(err); }
      } else if (confirm(`¿Quitar del historial ${nombre} de ${e.empresa}? Sus montos volverán a quedar pendientes.`)) {
        state[lista] = state[lista].filter((x) => x.id !== e.id);
        saveHistoriales();
        reconstruir();
        renderTodo();
      }
    });
  }

  function exportarHistorialXlsx(lista, hoja, archivo, cabecera, fila) {
    const aoa = [cabecera];
    for (const e of lista) for (const d of e.documentos) aoa.push(fila(e, d));
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = cabecera.map((c) => ({ wch: Math.max(10, c.length + 4) }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, hoja);
    XLSX.writeFile(wb, `${archivo}_${hoyISO()}.xlsx`);
  }

  function backup() {
    const blob = new Blob([JSON.stringify({ tipo: 'ipe-historial', version: 2, historial: state.historial, historialDevoluciones: state.historialDev, datosBancarios: state.bancos }, null, 1)], { type: 'application/json' });
    saveAs(blob, `respaldo_historial_IPE_${hoyISO()}.json`);
  }

  async function importar(file) {
    if (!file) return;
    try {
      const json = JSON.parse(await file.text());
      const memos = Array.isArray(json) ? json : json.historial || [];
      const devs = Array.isArray(json) ? [] : json.historialDevoluciones || [];
      const valido = (l) => Array.isArray(l) && l.every((e) => e.id && Array.isArray(e.documentos));
      if (!valido(memos) || !valido(devs)) throw new Error('El archivo no es un respaldo válido del historial.');
      const sumar = (destino, nuevos) => {
        const ids = new Set(state[destino].map((e) => e.id));
        const add = nuevos.filter((e) => !ids.has(e.id));
        state[destino].push(...add);
        return add.length;
      };
      const nm = sumar('historial', memos);
      const nd = sumar('historialDev', devs);
      Object.entries((!Array.isArray(json) && json.datosBancarios) || {}).forEach(([rut, b]) => {
        if (!state.bancos[rut] || (b.fecha || '') > (state.bancos[rut].fecha || '')) state.bancos[rut] = b;
      });
      saveHistoriales();
      reconstruir();
      renderTodo();
      alert(`Se importaron ${nm} memo(s) y ${nd} devolución(es).`);
    } catch (err) {
      alert(`No se pudo importar: ${err.message}`);
    }
  }

  // ---------- eventos ----------
  /** Edición de campos en tarjetas de memos o devoluciones. */
  function eventosTarjetas(contenedor, grupos, refresh, rerender) {
    $(contenedor).addEventListener('input', (e) => {
      const card = e.target.closest('[data-g]');
      if (!card) return;
      const gi = Number(card.dataset.g);
      const g = state[grupos][gi];
      if (e.target.dataset.b) {
        g.banco[e.target.dataset.b] = e.target.value;
        if (e.target.dataset.b === 'banco') {
          const otro = card.querySelector('[data-b="bancoOtro"]');
          otro.hidden = e.target.value !== 'Otro';
          if (!otro.hidden) otro.focus();
        }
        return refresh(gi);
      }
      if (e.target.matches('[data-img-input]')) {
        const file = e.target.files[0];
        e.target.value = '';
        if (file) rerender.imagen(file, gi);
        return;
      }
      const f = e.target.dataset.f;
      if (!f) return;
      const ri = Number(e.target.dataset.r);
      const row = g.rows[ri];
      if (f === 'incluir') row.incluir = e.target.checked;
      else if (f === 'montoDevolver') row.montoDevolver = e.target.value.trim() === '' ? '' : fmt.toNumber(e.target.value);
      else {
        const apl = row.aplicaciones[Number(e.target.dataset.a)];
        if (f === 'docto') apl.docto = e.target.value;
        else apl.monto = e.target.value.trim() === '' ? '' : fmt.toNumber(e.target.value);
      }
      refresh(gi);
    });
    $(contenedor).addEventListener('click', (e) => {
      const card = e.target.closest('[data-g]');
      const t = e.target.closest('button');
      if (!card || !t) return;
      const gi = Number(card.dataset.g);
      const g = state[grupos][gi];
      if (t.dataset.download !== undefined) rerender.download(gi);
      else if (t.dataset.img !== undefined) card.querySelector('[data-img-input]').click();
      else if (t.dataset.bancoSi !== undefined) decidirBanco(g, gi, true);
      else if (t.dataset.bancoNo !== undefined) decidirBanco(g, gi, false);
      else if (t.dataset.add !== undefined) {
        g.rows[Number(t.dataset.add)].aplicaciones.push({ docto: '', monto: '' });
        rerender.card(gi);
      } else if (t.dataset.del !== undefined) {
        const [ri, ai] = t.dataset.del.split('-').map(Number);
        g.rows[ri].aplicaciones.splice(ai, 1);
        rerender.card(gi);
      }
    });
  }

  // ---------- vistas: la sección de memos y devoluciones se comparte entre el Excel del mes y las carpetas ----------
  const CONTEXTOS = { 'ingresos/aplicaciones': 'mensual', 'ingresos/carpetas/aplicaciones': 'carpeta-aplicar', 'ingresos/carpetas/devoluciones': 'carpeta-devolver' };
  const PESTANAS = { 'carpeta-aplicar': ['memos', 'historial'], 'carpeta-devolver': ['devoluciones', 'historial-dev'] };
  const NOMBRE_CONTEXTO = { mensual: 'el Excel del mes', 'carpeta-aplicar': 'Carpetas externas (aplicaciones)', 'carpeta-devolver': 'Carpetas externas (devoluciones)' };

  function elegirPestana(b) {
    if (!b) return;
    document.querySelectorAll('.tabs button').forEach((x) => x.setAttribute('aria-selected', String(x === b)));
    document.querySelectorAll('.tab').forEach((t) => { t.hidden = t.id !== `tab-${b.dataset.tab}`; });
  }

  /** Lleva la sección de memos y devoluciones a la vista y muestra solo las pestañas que corresponden. */
  function mostrarContexto(vista) {
    const ctx = CONTEXTOS[vista];
    if (!ctx) return;
    const slot = document.querySelector(`.vista[data-vista="${vista}"] [data-slot]`);
    const cont = $('contenido');
    if (slot && cont.parentElement !== slot) slot.appendChild(cont);
    cont.hidden = state.contexto !== ctx;
    const visibles = PESTANAS[ctx];
    const botones = [...document.querySelectorAll('.tabs button')];
    botones.forEach((b) => { b.hidden = !!visibles && !visibles.includes(b.dataset.tab); });
    const sel = botones.find((b) => b.getAttribute('aria-selected') === 'true');
    if (!sel || sel.hidden) elegirPestana(botones.find((b) => !b.hidden));
  }

  /** Cargar otros datos reemplaza los actuales (el historial y los datos bancarios guardados se conservan). */
  function confirmarReemplazo(ctx) {
    if (!state.contexto || state.contexto === ctx) return true;
    return confirm(`Ya hay datos cargados desde ${NOMBRE_CONTEXTO[state.contexto]}. Si continúas, se reemplazan por los nuevos (el historial y los Word ya descargados se conservan). ¿Continuar?`);
  }

  // ---------- carpetas externas ----------
  // Aplicaciones: devengo + Mayor Aux. Devoluciones: informe de deuda + Mayor Aux. Cada uno en Excel, PDF o imagen.
  const ANTECEDENTES = { aplicar: ['devengo', 'mayor'], devolver: ['informe', 'mayor'] };
  const NOMBRE_ANT = { devengo: 'Devengo', mayor: 'Mayor Aux', informe: 'Informe de deuda' };
  const ACCION_ANT = { devengo: 'leer_devengo', mayor: 'leer_mayor', informe: 'leer_informe_deuda' };
  const subidos = { aplicar: { devengo: [], mayor: [] }, devolver: { informe: [], mayor: [] } };
  const rutDe = (g) => carpetas.rutClave(g.rut, g.dv);
  const expedienteDe = (g) => (state.carpeta ? state.carpeta.porRut.get(rutDe(g)) : null);
  const SIN_RUT = carpetas.rutClave('', '');

  /** Descompresión zlib con la API del navegador (los PDF usan FlateDecode). */
  async function inflar(bytes) {
    const ds = new DecompressionStream('deflate');
    const escritor = ds.writable.getWriter();
    escritor.write(bytes).catch(() => {});
    escritor.close().catch(() => {});
    const lector = ds.readable.getReader();
    const partes = [];
    let total = 0;
    try {
      for (;;) {
        const { done, value } = await lector.read();
        if (done) break;
        partes.push(value);
        total += value.length;
      }
    } catch (err) {
      if (!total) throw err; // datos sobrantes al final del flujo: se usa lo ya descomprimido
    }
    const out = new Uint8Array(total);
    let k = 0;
    for (const p of partes) { out.set(p, k); k += p.length; }
    return out;
  }

  /** Texto de un PDF por líneas, en orden de lectura ([] si es escaneado o no se puede leer). */
  async function lineasPdf(file) {
    try {
      const doc = await pdfTexto.abrir(new Uint8Array(await file.arrayBuffer()), inflar);
      return doc.paginas.flatMap((p) => pdfTexto.lineas(p).map((l) => l.texto)).filter((t) => String(t).trim());
    } catch (err) {
      console.error(err);
      return [];
    }
  }

  /** Hojas de un Excel como tablas (las vacías se omiten). */
  async function tablasExcel(file) {
    const wb = XLSX.read(await file.arrayBuffer(), { cellDates: true, dense: true });
    return wb.SheetNames.map((n) => XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '', blankrows: false })).filter((a) => a.length);
  }

  /** Lee con Claude: un texto (tabla o PDF con texto) o el archivo (imagen o PDF escaneado). */
  async function leerConClaude(tipo, file, texto) {
    const { datos } = texto ? await lectura.leerTexto(ACCION_ANT[tipo], texto) : await lectura.leer(ACCION_ANT[tipo], file);
    return datos;
  }

  /**
   * Lee un antecedente. Devuelve { tipo, nombre, via: 'local'|'claude', filas (mayor) | devengos | informe, nota }.
   * Primero intenta leerlo en el navegador (Excel del Mayor Aux, PDF del sistema); si no, lo envía a Claude.
   */
  async function leerAntecedente(tipo, file) {
    const a = { tipo, nombre: file.name, via: 'local', nota: '' };
    const formato = carpetas.formato(file.name);
    if (formato === 'otro') throw new Error(`"${file.name}": formato no soportado. Usa Excel, PDF o imagen.`);
    let texto = '';
    if (formato === 'excel') {
      if (tipo === 'mayor') {
        try {
          const libro = await leerLibro(file);
          a.filas = parser.parseAoa(leerHoja(libro, libro.elegida.nombre)).rows;
          if (a.filas.length) return a;
        } catch (err) { /* formato distinto: lo lee Claude */ }
      }
      const tablas = await tablasExcel(file);
      if (tipo === 'devengo') {
        a.devengos = tablas.flatMap(carpetas.devengoDesdeAoa);
        if (a.devengos.length) return a;
      } else if (tipo === 'informe') {
        const inf = tablas.map(carpetas.informeDesdeAoa).find((x) => x.totalLeido);
        if (inf) { a.informe = inf; return a; }
      }
      texto = tablas.map((t) => carpetas.aoaTexto(t)).join('\n\n');
      if (!texto.trim()) throw new Error(`"${file.name}" no tiene datos.`);
    } else if (formato === 'pdf') {
      const lineas = await lineasPdf(file);
      if (tipo === 'devengo') {
        a.devengos = carpetas.leerDevengo(lineas);
        if (a.devengos.length) return a;
      } else if (tipo === 'informe' && lineas.some((l) => /INFORME DE DEUDA/i.test(l))) {
        const inf = carpetas.leerInformeDeuda(lineas);
        if (inf.totalLeido || inf.documentos.length) { a.informe = inf; return a; }
      }
      if (lineas.length >= 3) texto = lineas.join('\n');
    }
    a.via = 'claude';
    const datos = await leerConClaude(tipo, file, texto);
    if (tipo === 'mayor') a.filas = parser.parseAoa(carpetas.mayorDesdeLectura(datos)).rows;
    else if (tipo === 'devengo') a.devengos = carpetas.devengoDesdeLectura(datos);
    else a.informe = carpetas.informeDesdeLectura(datos);
    if (datos.observaciones) a.nota = `Claude: ${datos.observaciones}`;
    return a;
  }

  /** Arma un expediente por cliente (RUT del Mayor Aux) con sus devengos o informes de deuda. */
  function armarExpedientes(tipo, leidos) {
    const estado = tipo === 'aplicar' ? 'APLICAR' : 'DEVOLVER';
    const mayores = leidos.filter((a) => a.tipo === 'mayor');
    const filas = mayores.flatMap((a) => (a.filas || []).map((r) => ({ ...r, archivo: a.nombre })));
    const clave = (x) => carpetas.rutClave(x.rut, x.dv);
    const otros = leidos.filter((a) => a.tipo !== 'mayor');
    const rutsOtros = new Set(otros.flatMap((a) => (a.devengos ? a.devengos.map(clave) : a.informe ? [clave(a.informe)] : [])).filter((k) => k !== SIN_RUT));
    let ruts = [...new Set(filas.map(clave))];
    if (ruts.length > 1 && rutsOtros.size) {
      const comunes = ruts.filter((r) => rutsOtros.has(r));
      if (comunes.length) ruts = comunes;
    }
    if (ruts.length > 15) throw new Error(`El Mayor Aux tiene ${ruts.length} clientes: sube el Mayor Aux del cliente (o un ${tipo === 'aplicar' ? 'devengo' : 'informe de deuda'} con su RUT).`);
    const unico = ruts.length === 1;
    const delCliente = (rut, k) => (unico ? k === SIN_RUT || k === rut : k === rut);
    return ruts.map((rut) => {
      const propias = filas.filter((r) => clave(r) === rut);
      const e = {
        tipo, rut,
        razon: (propias[0] && propias[0].razon) || '',
        filas: propias.map((r) => ({ ...r, estado, categoria: estado })),
        mayores: [...new Set(propias.map((r) => r.archivo))],
        archivos: leidos,
        devengos: otros.flatMap((a) => a.devengos || []).filter((d) => delCliente(rut, clave(d))),
        informes: otros.map((a) => a.informe).filter((i) => i && delCliente(rut, clave(i))),
        checks: [],
      };
      if (tipo === 'aplicar') {
        e.otrosRuts = [...new Set(otros.flatMap((a) => a.devengos || []).map(clave).filter((k) => k !== SIN_RUT && k !== rut && !ruts.includes(k)))];
      }
      return e;
    });
  }

  /** Reglas de negocio de cada expediente; deja las tarjetas listas (documentos a aplicar, casillas). */
  function revisarExpedientes() {
    const c = state.carpeta;
    for (const e of c.expedientes) {
      const grupos = (c.tipo === 'aplicar' ? state.memoGroups : state.devGroups).filter((g) => rutDe(g) === e.rut);
      e.saldo = grupos.reduce((s, g) => s + g.rows.reduce((t, r) => t + r.saldoInicial, 0), 0);
      if (c.tipo === 'aplicar') {
        e.checks = carpetas.revisarAplicacion(e);
        const docs = e.devengos.filter((d) => d.saldo > 0).map((d) => ({ tipo: d.docto, numero: d.numero, monto: d.saldo }));
        if (grupos.length && docs.length) {
          aplicarDocumentos(grupos, { documentos: docs, rut_cliente: fmt.formatRut(e.rut.split('-')[0], e.rut.split('-')[1]), razon_social: e.razon }, null);
          grupos[0].lectura.resumen = `Documentos a aplicar tomados del devengo (${docs.length}).`;
        }
      } else {
        e.checks = carpetas.revisarDevolucion(e);
        const inf = e.informes[e.informes.length - 1];
        if (!inf || inf.total > 0) grupos.forEach((g) => g.rows.forEach((r) => { r.incluir = false; }));
        if (inf && inf.total === 0 && grupos.length && !grupos.some((g) => conDatos(g.banco))) {
          e.checks.push({ nivel: 'aviso', texto: 'Completa los datos bancarios del cliente en la tarjeta (o usa "Leer datos bancarios (imagen)").' });
        }
      }
      if (!grupos.length && e.mayores.length) e.checks.push({ nivel: 'aviso', texto: 'El Mayor Aux no tiene saldos acreedores pendientes para este cliente.' });
    }
  }

  function carpetaHtml(g) {
    const e = expedienteDe(g);
    if (!e) return '';
    const v = carpetas.veredicto(state.carpeta.tipo, e.checks);
    const icono = { ok: '✔', aviso: '⚠', error: '✖' };
    return `<div class="carpeta">
        <div class="carpeta-head"><b>Antecedentes</b> <span class="veredicto ${v.clase}">${esc(v.texto)}</span></div>
        <ul class="checks">${e.checks.map((c) => `<li class="${c.nivel}"><span aria-hidden="true">${icono[c.nivel]}</span> ${esc(c.texto)}</li>`).join('')}</ul>
        <details><summary>Archivos leídos (${e.archivos.length})</summary><ul class="archivos">${e.archivos.map((a) => `<li><b>${esc(NOMBRE_ANT[a.tipo])}</b>: ${esc(a.nombre)} <span class="muted">— ${a.via === 'claude' ? 'leído con Claude' : 'leído en el navegador'}${a.nota ? `. ${esc(a.nota)}` : ''}</span></li>`).join('')}</ul></details>
      </div>`;
  }

  function limpiarCarpetas() {
    document.querySelectorAll('[data-carpeta-estado], [data-carpeta-lectura]').forEach((el) => { el.textContent = ''; });
  }

  function limpiarMensual() {
    $('estado-carga').textContent = '';
    $('selector-hoja').hidden = true;
    $('aviso-estado').hidden = true;
    $('info-copia').hidden = true;
    $('archivo').value = '';
    state.copia = null;
  }

  /** Lista de archivos subidos en cada casilla y estado del botón "Generar caso". */
  function renderSubidos(tipo) {
    const zona = document.querySelector(`[data-carpeta="${tipo}"]`);
    for (const k of ANTECEDENTES[tipo]) {
      const caja = zona.querySelector(`[data-antecedente="${k}"]`);
      caja.classList.toggle('listo', subidos[tipo][k].length > 0);
      caja.querySelector('[data-lista]').innerHTML = subidos[tipo][k].map((f, i) =>
        `<li>${esc(f.name)} <button class="link" data-quitar="${i}" title="Quitar este archivo">Quitar</button></li>`).join('');
    }
    zona.querySelector('[data-generar]').disabled = !ANTECEDENTES[tipo].every((k) => subidos[tipo][k].length);
  }

  function agregarArchivos(tipo, k, files) {
    const nuevos = [...files].filter((f) => !carpetas.ignorar(f.name));
    const malos = nuevos.filter((f) => carpetas.formato(f.name) === 'otro');
    const lista = subidos[tipo][k];
    for (const f of nuevos) if (!malos.includes(f) && !lista.some((x) => x.name === f.name && x.size === f.size)) lista.push(f);
    const estado = document.querySelector(`[data-carpeta="${tipo}"] [data-carpeta-estado]`);
    estado.innerHTML = malos.length ? `<span class="neg">No se agregaron (formato no soportado, usa Excel, PDF o imagen): ${esc(malos.map((f) => f.name).join(', '))}.</span>` : '';
    renderSubidos(tipo);
  }

  /** Lee los antecedentes subidos y deja listas las tarjetas del caso a aplicar o a devolver. */
  async function generarCaso(tipo) {
    const ctx = tipo === 'aplicar' ? 'carpeta-aplicar' : 'carpeta-devolver';
    const zona = document.querySelector(`[data-carpeta="${tipo}"]`);
    const estado = zona.querySelector('[data-carpeta-estado]');
    const boton = zona.querySelector('[data-generar]');
    if (!confirmarReemplazo(ctx)) return;
    limpiarCarpetas();
    boton.disabled = true;
    const archivos = ANTECEDENTES[tipo].flatMap((k) => subidos[tipo][k].map((file) => ({ k, file })));
    try {
      const leidos = [];
      const errores = [];
      for (const [i, { k, file }] of archivos.entries()) {
        estado.textContent = `Leyendo ${NOMBRE_ANT[k]}: "${file.name}" (${i + 1} de ${archivos.length})…`;
        await pausa();
        try {
          leidos.push(await leerAntecedente(k, file));
        } catch (err) {
          console.error(err);
          errores.push(`${NOMBRE_ANT[k]} "${file.name}": ${err.message}`);
        }
      }
      const expedientes = armarExpedientes(tipo, leidos);
      const filas = expedientes.flatMap((e) => e.filas);
      if (!filas.length) {
        throw new Error(`No se pudieron leer los ingresos anticipados del Mayor Aux: es la base para preparar la ${tipo === 'aplicar' ? 'aplicación' : 'devolución'}.${errores.length ? ` ${errores.join(' · ')}` : ''}`);
      }
      state.carpeta = { tipo, expedientes, porRut: new Map(expedientes.map((e) => [e.rut, e])) };
      limpiarMensual();
      state.memoGroups = [];
      state.devGroups = [];
      usarFilas(filas, true, ctx);
      revisarExpedientes();
      renderTodo();
      const clientes = expedientes.map((e) => e.razon || e.rut).join(', ');
      estado.innerHTML = `<span class="ok">✔</span> Caso ${tipo === 'aplicar' ? 'a aplicar' : 'a devolver'} listo para ${esc(clientes)}. Revisa los antecedentes en la tarjeta antes de descargar.`
        + (errores.length ? `<br><span class="neg">No se pudo leer: ${esc(errores.join(' · '))}</span>` : '');
    } catch (err) {
      console.error(err);
      estado.innerHTML = `<span style="color:var(--danger)">${esc(err.message)}</span>`;
    } finally {
      renderSubidos(tipo);
    }
  }

  function iniciarCarpetas() {
    document.querySelectorAll('[data-carpeta]').forEach((zona) => {
      const tipo = zona.dataset.carpeta;
      zona.querySelectorAll('[data-antecedente]').forEach((caja) => {
        const k = caja.dataset.antecedente;
        caja.querySelector('input[type="file"]').addEventListener('change', (e) => {
          agregarArchivos(tipo, k, e.target.files);
          e.target.value = '';
        });
        caja.addEventListener('click', (e) => {
          const b = e.target.closest('[data-quitar]');
          if (!b) return;
          subidos[tipo][k].splice(Number(b.dataset.quitar), 1);
          renderSubidos(tipo);
        });
        caja.addEventListener('dragover', (e) => { e.preventDefault(); caja.classList.add('over'); });
        caja.addEventListener('dragleave', () => caja.classList.remove('over'));
        caja.addEventListener('drop', (e) => {
          e.preventDefault();
          caja.classList.remove('over');
          agregarArchivos(tipo, k, e.dataTransfer.files);
        });
      });
      zona.querySelector('[data-generar]').addEventListener('click', () => generarCaso(tipo));
    });
    window.addEventListener('ipe:vista', (e) => mostrarContexto(e.detail));
    mostrarContexto(Navegacion.actual());
  }

  // ---------- actualizar "Gestión realizada" desde el Excel de un responsable ----------
  const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const act = { destino: null, origen: null, res: null };
  const RESPONSABLE_DEFECTO = 'Yanina';

  /** Hojas del libro que tienen las columnas indicadas (según sus primeras filas). */
  function hojasCon(libro, claves) {
    return libro.hojas.filter((h) => {
      const c = parser.columnas(h.inicio);
      const tiene = (k) => (k === 'gestion' ? c.gestionMes !== undefined || c.gestion !== undefined : c[k] !== undefined);
      return c && claves.every(tiene);
    }).map((h) => h.nombre);
  }

  /** Hoja completa con la fila y columna reales de Excel (necesarias para escribir en el archivo). */
  function leerRegistros(libro, nombre) {
    libro.registros = libro.registros || {};
    if (!libro.registros[nombre]) {
      const wb = XLSX.read(libro.buf, { dense: true, sheets: nombre });
      const ws = wb.Sheets[nombre];
      const rango = XLSX.utils.decode_range(ws['!ref']);
      const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
      libro.registros[nombre] = actualizacion.registros(aoa, parser.parseAoa(aoa), { fila: rango.s.r, col: rango.s.c });
    }
    return libro.registros[nombre];
  }

  async function cargarArchivoAct(tipo, file) {
    act[tipo] = null;
    act.res = null;
    $('act-resultado').hidden = true;
    if (!file) return;
    if (!/\.xls[xm]$/i.test(file.name)) {
      $('act-estado').innerHTML = `<span style="color:var(--danger)">"${esc(file.name)}" debe ser un Excel .xlsx o .xlsm.</span>`;
      return;
    }
    $('act-estado').textContent = MSG_LEYENDO;
    await pausa();
    try {
      const libro = await leerLibro(file);
      const claves = tipo === 'destino' ? ['responsable', 'gestion'] : ['gestion'];
      const hojas = hojasCon(libro, claves);
      if (!hojas.length) {
        throw new Error(`"${file.name}" no tiene una hoja con las columnas ${tipo === 'destino' ? 'Responsable y ' : ''}"Gestión realizada durante el mes …".`);
      }
      // Hoja por defecto: la que la app elegiría como hoja de trabajo, si sirve; si no, la primera que sirva.
      const nombre = hojas.includes(libro.elegida.nombre) ? libro.elegida.nombre : hojas[0];
      act[tipo] = { file, libro, hojas, hoja: nombre };
      if (tipo === 'destino') {
        $('act-hoja').innerHTML = hojas.map((h) => `<option value="${esc(h)}" ${h === nombre ? 'selected' : ''}>${esc(h)}</option>`).join('');
        $('act-hoja-wrap').hidden = false;
      }
      $('act-estado').textContent = '';
      revisarAct(true);
    } catch (err) {
      console.error(err);
      $('act-estado').innerHTML = `<span style="color:var(--danger)">${esc(err.message)}</span>`;
    }
  }

  /** Empareja ambos Excel y muestra los cambios. elegirResponsable: proponer el del Excel actualizado. */
  function revisarAct(elegirResponsable) {
    act.res = null;
    $('act-resultado').hidden = true;
    if (!act.destino || !act.origen) {
      $('act-estado').textContent = act.destino ? 'Ahora selecciona el Excel actualizado.' : act.origen ? 'Ahora selecciona el Excel sin actualizar.' : '';
      return;
    }
    try {
      const D = leerRegistros(act.destino.libro, act.destino.hoja);
      const O = leerRegistros(act.origen.libro, act.origen.hoja);
      const lista = actualizacion.responsables(D.rows);
      if (!lista.length) throw new Error(`La hoja "${act.destino.hoja}" no tiene responsables en la columna Responsable.`);
      const previo = $('act-resp').value;
      let elegido = previo && lista.some((r) => r.nombre === previo) ? previo : lista[0].nombre;
      if (elegirResponsable) {
        // Por defecto Yanina; si no está, el responsable principal del Excel actualizado.
        const buscar = (n) => n && lista.find((r) => actualizacion.normNombre(r.nombre) === actualizacion.normNombre(n));
        const enDestino = buscar(RESPONSABLE_DEFECTO) || buscar((actualizacion.responsables(O.rows)[0] || {}).nombre);
        if (enDestino) elegido = enDestino.nombre;
      }
      $('act-resp').innerHTML = lista.map((r) => `<option value="${esc(r.nombre)}" ${r.nombre === elegido ? 'selected' : ''}>${esc(r.nombre)} (${r.n})</option>`).join('');
      $('act-resp-wrap').hidden = false;

      const res = actualizacion.emparejar(D.rows, O.rows, elegido);
      act.res = { ...res, col: D.col, titulo: D.titulo || O.titulo, responsable: elegido };
      renderAct();
    } catch (err) {
      console.error(err);
      $('act-estado').innerHTML = `<span style="color:var(--danger)">${esc(err.message)}</span>`;
    }
  }

  function renderAct() {
    const r = act.res;
    const fila = (x) => x.destino || x;
    const doc = (x) => `${esc(fila(x).doc)} ${esc(fila(x).nro)}`;
    const lista = (titulo, items, nota) => (items.length
      ? `<p><b>${items.length}</b> ${titulo}${nota ? ` ${nota}` : ''}: ${items.map((x) => `fila ${fila(x).fila} (${esc(fila(x).razon)}, ${doc(x)})`).join('; ')}.</p>`
      : '');
    $('act-resumen').innerHTML =
      `<p><b>${r.cambios.length}</b> de ${r.total} registros de <b>${esc(r.responsable)}</b> se actualizarán en la columna ${r.col} ("${esc(r.titulo || 'Gestión realizada')}") de la hoja "${esc(act.destino.hoja)}".` +
      `${r.iguales.length ? ` ${r.iguales.length} ya estaban al día.` : ''}</p>` +
      lista('no están en el Excel actualizado y quedan como estaban', r.sinPar) +
      lista('tienen el mismo documento repetido sin poder distinguirlo por comprobante y quedan como estaban', r.ambiguos) +
      lista('tienen esa columna vacía en el Excel actualizado y quedan como estaban', r.vacios);
    $('act-resumen').className = `notice ${r.sinPar.length || r.ambiguos.length || r.vacios.length ? '' : 'ok-notice'}`;
    $('act-tabla').innerHTML = r.cambios.length
      ? `<table><thead><tr><th class="n">Fila</th><th>Empresa</th><th>Documento</th><th>Último paso antes</th><th>Último paso actualizado</th></tr></thead><tbody>${
        r.cambios.map((c) => `<tr><td class="n">${c.destino.fila}</td><td>${esc(c.destino.razon)}</td><td>${doc(c)}</td>` +
          `<td>${esc(parser.ultimaGestion(c.antes)) || '<span class="muted">(vacío)</span>'}</td><td title="${esc(c.nuevo)}">${esc(parser.ultimaGestion(c.nuevo))}</td></tr>`).join('')
      }</tbody></table>`
      : '';
    $('act-descargar').disabled = !r.cambios.length;
    $('act-usar').disabled = false;
    $('act-estado').textContent = '';
    $('act-resultado').hidden = false;
  }

  /** Escribe los cambios en una copia del Excel original (conserva hojas, formato y fórmulas). */
  async function generarAct() {
    const r = act.res;
    const zip = new PizZip(act.destino.libro.buf);
    const ruta = actualizacion.rutaHoja(zip.file('xl/workbook.xml').asText(), zip.file('xl/_rels/workbook.xml.rels').asText(), act.destino.hoja);
    const hoja = zip.file(ruta);
    if (!hoja) throw new Error(`No se encontró el archivo interno de la hoja "${act.destino.hoja}".`);
    const w = actualizacion.escribirCeldas(hoja.asText(), r.cambios.map((c) => ({ fila: c.destino.fila, col: r.col, valor: c.nuevo })));
    if (w.faltantes.length) throw new Error(`No se encontraron en la hoja las filas ${w.faltantes.join(', ')}.`);
    zip.file(ruta, w.xml);
    const blob = zip.generate({ type: 'blob', compression: 'DEFLATE', mimeType: XLSX_MIME });
    const base = act.destino.file.name.replace(/\.xls[xm]$/i, '');
    const ext = (act.destino.file.name.match(/\.xls[xm]$/i) || ['.xlsx'])[0];
    const nombre = `${base} - Gestión actualizada ${r.responsable} ${hoyISO()}${ext}`;
    return new File([blob], nombre, { type: XLSX_MIME });
  }

  /**
   * cargar = false: descarga el Excel resultante. cargar = true: genera los casos con él (memos y devoluciones)
   * solo con los registros del responsable; si no hubo cambios, usa el Excel sin actualizar tal cual.
   */
  async function descargarAct(cargar) {
    $('act-estado').textContent = cargar ? 'Generando los casos…' : 'Generando el Excel actualizado…';
    await pausa();
    try {
      const r = act.res;
      const file = r.cambios.length ? await generarAct() : act.destino.file;
      if (!cargar) {
        saveAs(file, file.name);
        $('act-estado').innerHTML = `<span class="ok">✔</span> Se descargó "${esc(file.name)}" con ${r.cambios.length} registros actualizados.`;
        return;
      }
      state.respPreferido = r.responsable;
      state.archivoAct = r.cambios.length ? file : null;
      await handleFile(file);
      $('act-estado').innerHTML = `<span class="ok">✔</span> Casos generados con "${esc(file.name)}" (${r.cambios.length} registros actualizados), solo con los registros de <b>${esc(r.responsable)}</b>.`;
      $('contenido').scrollIntoView({ behavior: 'smooth', block: 'start' });
    } catch (err) {
      console.error(err);
      $('act-estado').innerHTML = `<span style="color:var(--danger)">${esc(err.message)}</span>`;
    }
  }

  function init() {
    const local = location.protocol === 'file:';
    $('modo-local').hidden = !local;
    $('modo-web').hidden = local;
    loadConfig();
    loadHistoriales();
    $('archivo').addEventListener('change', (e) => { state.respPreferido = null; handleFile(e.target.files[0]); });
    const drop = $('carga');
    drop.addEventListener('dragover', (e) => { e.preventDefault(); drop.classList.add('over'); });
    drop.addEventListener('dragleave', () => drop.classList.remove('over'));
    drop.addEventListener('drop', (e) => { e.preventDefault(); drop.classList.remove('over'); state.respPreferido = null; handleFile(e.dataTransfer.files[0]); });

    document.querySelectorAll('.tabs button').forEach((b) => b.addEventListener('click', () => elegirPestana(b)));
    iniciarCarpetas();

    $('cfg-resp').addEventListener('change', (e) => {
      state.responsable = e.target.value;
      usarFilas(state.rowsBase, state.tieneEstado);
    });
    $('act-destino').addEventListener('change', (e) => cargarArchivoAct('destino', e.target.files[0]));
    $('act-origen').addEventListener('change', (e) => cargarArchivoAct('origen', e.target.files[0]));
    $('act-hoja').addEventListener('change', (e) => { act.destino.hoja = e.target.value; revisarAct(false); });
    $('act-resp').addEventListener('change', () => revisarAct(false));
    $('act-descargar').addEventListener('click', () => descargarAct(false));
    $('act-usar').addEventListener('click', () => descargarAct(true));

    $('sel-hoja').addEventListener('change', (e) => {
      try { cargarHoja(e.target.value); } catch (err) { mostrarError(err); }
    });
    $('archivo-anterior').addEventListener('change', (e) => { copiarApuntes(e.target.files[0]); e.target.value = ''; });
    $('btn-hoja-trabajo').addEventListener('click', () => {
      try { descargarHojaTrabajo(); } catch (err) { mostrarError(err); }
    });
    $('cfg-fecha').addEventListener('change', () => {
      state.memoGroups.forEach((g, gi) => refreshMemo(gi));
      state.devGroups.forEach((g, gi) => refreshDev(gi));
    });
    $('filtro-bandera').addEventListener('change', renderListado);
    $('buscar-memos').addEventListener('input', (e) => filtrarTarjetas('memos', 'memoGroups', e.target.value, e.target));
    $('buscar-dev').addEventListener('input', (e) => filtrarTarjetas('devoluciones', 'devGroups', e.target.value, e.target));
    $('buscar').addEventListener('input', renderListado);

    eventosTarjetas('memos', 'memoGroups', refreshMemo, {
      download: downloadMemo,
      imagen: leerDocumentos,
      card: (gi) => {
        document.querySelector(`#memos [data-g="${gi}"]`).outerHTML = memoCardHtml(state.memoGroups[gi], gi);
        refreshMemo(gi);
      },
    });
    eventosTarjetas('devoluciones', 'devGroups', refreshDev, { download: downloadDev, imagen: leerBanco, card: () => {} });
    $('btn-img-memos').addEventListener('click', () => $('img-memos').click());
    $('img-memos').addEventListener('change', (e) => {
      const file = e.target.files[0];
      e.target.value = '';
      if (file) leerDocumentos(file);
    });
    $('btn-zip').addEventListener('click', downloadMemos);
    $('btn-zip-dev').addEventListener('click', downloadDevs);

    eventosHistorial('historial', 'historial', 'el memo');
    eventosHistorial('historial-dev', 'historialDev', 'la devolución');
    $('btn-hist-xlsx').addEventListener('click', () => exportarHistorialXlsx(state.historial, 'Historial memos', 'Historial_memos_IPE',
      ['Generado', 'Fecha', 'Empresa', 'RUT', 'Doc.', 'Nro.', 'Saldo pendiente', 'Aplicaciones', 'Total aplicado', 'Queda pendiente'],
      (e, d) => [new Date(e.generado).toLocaleString('es-CL'), e.fechaCompleta || e.fechaMemo, e.empresa, e.rut, d.doc, d.nro, d.saldoInicial ?? d.saldo, d.aplicaciones, d.aplicado, d.remanente]));
    $('btn-hist-dev-xlsx').addEventListener('click', () => exportarHistorialXlsx(state.historialDev, 'Historial devoluciones', 'Historial_devoluciones_IPE',
      ['Generado', 'Fecha', 'Empresa', 'RUT', 'Doc.', 'Nro.', 'Saldo pendiente', 'Devuelto', 'Queda pendiente', 'Banco', 'Tipo de cuenta', 'N° cuenta'],
      (e, d) => [new Date(e.generado).toLocaleString('es-CL'), e.fechaCompleta, e.empresa, e.rut, d.doc, d.nro, d.saldoInicial, d.devuelto, d.remanente, (e.banco?.banco === 'Otro' ? e.banco?.bancoOtro : e.banco?.banco) || '', e.banco?.tipoCuenta || '', e.banco?.numeroCuenta || '']));
    document.querySelectorAll('[data-backup]').forEach((b) => b.addEventListener('click', backup));
    document.querySelectorAll('[data-import]').forEach((i) => i.addEventListener('change', (e) => { importar(e.target.files[0]); e.target.value = ''; }));
  }

  init();
})();
