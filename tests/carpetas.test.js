// Pruebas de Carpetas externas con datos ficticios. Ejecutar: node --test tests/*.test.js
const test = require('node:test');
const assert = require('node:assert/strict');
const zlib = require('node:zlib');
const carpetas = require('../js/carpetas.js');
const pdfTexto = require('../js/pdftexto.js');

const INFORME_CON_DEUDA = [
  'Reporte:RAC000INF07', 'INFORME DE DEUDA AL02/12/2026', 'CLIENTE EMPRESA FICTICIA SPA', 'RUT 11111111 - 1',
  'CONCESIONES ADEUDADAS',
  'Unidad N° Docto T/D T/F F. Vcto Est. Monto Reajuste Interés Iva Total',
  '1101 55236 ND CO 30-11-2026 EM 2.455 0 0 0 2.455',
  '1101 472911 FE CO 27-11-2026 EM 251.390 1.257 3.790 0 256.437',
  'Total: 253.845 1.257 3.790 0 258.892',
  'CONCESIONES PENDIENTES DE PAGO',
  '1101 55513 ND CO 28-12-2026 EM 4.792 4.792',
  'RESUMEN',
  'TOTAL Monto Reajuste Interés Iva Total',
  '258.637 1.257 3.790 0 263.684',
];
const INFORME_SIN_DEUDA = ['INFORME DE DEUDA AL31/12/2026', 'CLIENTE OTRA EMPRESA S.A.', 'RUT 22222222 - 2', 'RESUMEN', 'TOTAL Monto Reajuste Interés Iva Total', '0 0 0 0 0'];

test('clasifica los antecedentes por su texto y, si no hay texto, por su nombre', () => {
  assert.equal(carpetas.clasificar('x.pdf', INFORME_CON_DEUDA.join('\n')), 'informe');
  assert.equal(carpetas.clasificar('x.pdf', 'DEPARTAMENTO FINANZAS Devengaciones'), 'devengo');
  assert.equal(carpetas.clasificar('x.pdf', 'M E M O R A N D O N° 14/2/1/2026'), 'memo');
  assert.equal(carpetas.clasificar('x.docx', 'OF. (O) Nº___/\nOBJ.:Solicita efectuar devolución'), 'oficio');
  assert.equal(carpetas.clasificar('x.pdf', 'El jue, 26 nov 2026 a las 10:24, Ana (<ana@empresa.cl>) escribió:'), 'correo');
  assert.equal(carpetas.clasificar('MEMO EMPRESA.doc', ''), 'memo');
  assert.equal(carpetas.clasificar('captura.png', ''), 'imagen');
  assert.equal(carpetas.clasificar('otro.pdf', 'texto cualquiera'), 'otro');
  assert.ok(carpetas.ignorar('carpeta/~$MEMO.docx'));
  assert.ok(!carpetas.ignorar('carpeta/MEMO.docx'));
});

test('informe de deuda: documentos, secciones y total del resumen', () => {
  const inf = carpetas.leerInformeDeuda(INFORME_CON_DEUDA);
  assert.equal(inf.fecha, '02/12/2026');
  assert.equal(inf.cliente, 'EMPRESA FICTICIA SPA');
  assert.equal(carpetas.rutClave(inf.rut, inf.dv), '11111111-1');
  assert.equal(inf.documentos.length, 3);
  assert.deepEqual(inf.documentos[1], { seccion: 'CONCESIONES ADEUDADAS', unidad: '1101', numero: '472911', tipo: 'FE', vencimiento: '27-11-2026', monto: 251390, total: 256437 });
  assert.equal(inf.documentos[2].seccion, 'CONCESIONES PENDIENTES DE PAGO');
  assert.equal(inf.total, 263684);
  const cero = carpetas.leerInformeDeuda(INFORME_SIN_DEUDA);
  assert.equal(cero.total, 0);
  assert.ok(cero.totalLeido);
});

test('devengo: documento, saldo y estado', () => {
  const d = carpetas.leerDevengo(['11111111 - 1 EMPRESA FICTICIA FEE 472911 472911 10/11/2026 27/11/2026 251.390 0 0 0 251.390 SE AUTORIZADA']);
  assert.deepEqual(d, [{ rut: '11111111', dv: '1', razon: 'EMPRESA FICTICIA', docto: 'FEE', numero: '472911', emision: '10/11/2026', vencimiento: '27/11/2026', devengado: 251390, saldo: 251390, estado: 'AUTORIZADA' }]);
});

test('memo ya emitido: número, fecha, firma y tabla de aplicaciones', () => {
  const m = carpetas.leerMemo(['M E M O R A N D O N° 14/2/999/2026', 'Santiago, 3 de diciembre de 2026', 'EFE 40000 $26 Abonar FEE 472911 $26', 'Documento firmado con Firma Electrónica Avanzada']);
  assert.equal(m.numero, '14/2/999/2026');
  assert.equal(m.fecha, '3 de diciembre de 2026');
  assert.ok(m.firmado);
  assert.deepEqual(m.aplicaciones, [{ doc: 'EFE', nro: '40000', monto: 26, docto: 'Abonar FEE 472911', montoAplicar: 26 }]);
});

test('oficio y correos: datos bancarios del cliente (sin correos de la DGAC)', () => {
  const o = carpetas.leerOficio('REF.:Correo electrónico de ana@dgac.gob.cl de fecha 26.11.2026\nCorresponde a transferencia Banco Chile el día 10-07-2026\nDatos para devolución\nTipo Cuenta:Cuenta Corriente\nNúmero de Cuenta:5900603\nBanco:Santander\nCorreo electrónico:pagos@empresa.cl\nSaluda a Ud.,');
  assert.deepEqual({ ...o }, { tipoCuenta: 'Cuenta Corriente', numeroCuenta: '5900603', banco: 'Santander', correos: ['pagos@empresa.cl'], referencia: 'Correo electrónico de ana@dgac.gob.cl de fecha 26.11.2026' });
  const b = carpetas.leerBancoTexto('Les envío los datos: cuenta vista N° 12-345-678 del Banco Estado. Avisar a tesoreria@empresa.cl y ana@dgac.gob.cl');
  assert.equal(b.tipoCuenta, 'Cuenta Vista');
  assert.equal(b.numeroCuenta, '12-345-678');
  assert.equal(b.banco, 'Estado');
  assert.deepEqual(b.correos, ['tesoreria@empresa.cl']);
});

/** Hilo de correo impreso desde Gmail (del más reciente al más antiguo), con la tabla como imagen. */
const HILO = [
  { texto: '2/12/26, 11:20 Correo de Dirección General de Aeronautica Civil - Re: Saldo a Favor' },
  { texto: 'Analista Uno <analista@dgac.gob.cl>' },
  { texto: 'Jefa Dos <jefa@dgac.gob.cl> 2 de diciembre de 2026 a las 10:19' },
  { texto: 'Para: Analista Uno <analista@dgac.gob.cl>' },
  { texto: 'Buen día, de acuerdo a lo conversado, favor gestionar memo de aplicación.' },
  { texto: 'El jue, 26 nov 2026 a las 10:24, Cliente Tres (<cliente@empresa.cl>) escribió:' },
  { texto: 'Estimada, agradezco la información. Autorizo la aplicación del saldo a favor de $19.930 a los documentos pendientes de pago.' },
  { imagen: { num: 9, ancho: 90, alto: 30 } }, // logo de la firma: no es la tabla
  { texto: 'On Wed, 25 Nov 2026 at 14:25, Analista Uno <analista@dgac.gob.cl> wrote:' },
  { texto: 'Junto con saludar, se informa que tiene un saldo a favor de $19.930. Se agradecerá nos autorice a aplicar dicho monto a los siguientes documentos.' },
  { imagen: { num: 27, ancho: 515, alto: 390 } },
  { texto: 'El lun, 24 ago 2026 a las 15:28, Cliente Tres (<cliente@empresa.cl>) escribió:' },
  { texto: 'Autorizo la aplicación del monto al total facturado.' },
  { imagen: { num: 35, ancho: 294, alto: 325 } },
  { texto: 'https://mail.google.com/mail/u/0/?ik=abc 2/4' },
];

test('correo de aplicación: autorización más reciente del cliente, monto, solicitud y su tabla', () => {
  const msgs = carpetas.mensajes(HILO);
  assert.deepEqual(msgs.map((m) => m.correo), ['jefa@dgac.gob.cl', 'cliente@empresa.cl', 'analista@dgac.gob.cl', 'cliente@empresa.cl']);
  const r = carpetas.revisarCorreoAplicacion(msgs);
  assert.equal(r.autorizacion.correo, 'cliente@empresa.cl');
  assert.equal(r.autorizacion.monto, 19930);
  assert.match(r.autorizacion.frase, /^Autorizo la aplicación del saldo a favor de \$19\.930/);
  assert.equal(r.solicitud.saldo, 19930);
  assert.deepEqual(r.imagenes.map((i) => i.num), [27]);
  assert.match(r.instruccion.frase, /gestionar memo de aplicación/);
  assert.equal(r.rechazo, null);
});

test('correo sin autorización o con rechazo', () => {
  const sin = carpetas.revisarCorreoAplicacion(carpetas.mensajes([{ texto: 'El lun, 1 dic 2026 a las 9:00, Cliente (<c@empresa.cl>) escribió:' }, { texto: 'Recibido, lo reviso.' }]));
  assert.equal(sin.autorizacion, null);
  const no = carpetas.revisarCorreoAplicacion(carpetas.mensajes([{ texto: 'El lun, 1 dic 2026 a las 9:00, Cliente (<c@empresa.cl>) escribió:' }, { texto: 'No autorizo la aplicación. Solicito la devolución del saldo.' }]));
  assert.equal(no.autorizacion, null);
  assert.ok(no.rechazo);
  const checks = carpetas.revisarAplicacion({ tipo: 'aplicar', correos: [no], informes: [], devengos: [], memos: [], imagenes: [] }, 100);
  assert.equal(carpetas.veredicto('aplicar', checks).clase, 'error');
});

test('aplicación: autorización y diferencia con el saldo del Mayor Aux', () => {
  const r = carpetas.revisarCorreoAplicacion(carpetas.mensajes(HILO));
  const checks = carpetas.revisarAplicacion({ tipo: 'aplicar', correos: [r], informes: [], devengos: [], memos: [{ numero: '', archivo: 'MEMO.doc' }, { numero: '', archivo: 'MEMO.pdf' }], imagenes: [] }, 19922);
  assert.equal(checks[0].nivel, 'ok');
  assert.ok(checks.some((c) => c.nivel === 'aviso' && /diferencia \$ 8/.test(c.texto)));
  assert.equal(checks.filter((c) => /ya incluye un memo/.test(c.texto)).length, 1, 'el mismo memo en .doc y .pdf avisa una vez');
  assert.equal(carpetas.veredicto('aplicar', checks).texto, 'Lista para aplicar · revisar avisos');
  const sinCorreo = carpetas.revisarAplicacion({ tipo: 'aplicar', correos: [], informes: [], devengos: [], memos: [], imagenes: [] }, 100);
  assert.equal(sinCorreo[0].nivel, 'error');
});

test('devolución: procede solo si el informe de deuda está en $0', () => {
  const base = { tipo: 'devolver', devengos: [], memos: [], oficios: [] };
  const procede = carpetas.revisarDevolucion({ ...base, informes: [carpetas.leerInformeDeuda(INFORME_SIN_DEUDA)] }, 22557, '22222222-2');
  assert.equal(carpetas.veredicto('devolver', procede).texto, 'Procede devolución');
  const conDeuda = carpetas.revisarDevolucion({ ...base, informes: [carpetas.leerInformeDeuda(INFORME_CON_DEUDA)] }, 100, '11111111-1');
  assert.equal(carpetas.veredicto('devolver', conDeuda).texto, 'No procede la devolución');
  assert.match(conDeuda[0].texto, /deuda por \$ 263\.684/);
  const sinInforme = carpetas.revisarDevolucion({ ...base, informes: [] }, 100, '11111111-1');
  assert.equal(carpetas.veredicto('devolver', sinInforme).texto, 'Faltan antecedentes');
  const otroRut = carpetas.revisarDevolucion({ ...base, informes: [carpetas.leerInformeDeuda(INFORME_SIN_DEUDA)] }, 100, '11111111-1');
  assert.ok(otroRut.some((c) => c.nivel === 'error' && /otro RUT/.test(c.texto)));
});

test('documentos del correo contra el informe de deuda', () => {
  const inf = carpetas.leerInformeDeuda(INFORME_CON_DEUDA);
  const a = carpetas.verificarDocumentos([
    { tipo: 'FE', numero: '472911', monto: 251390 },
    { tipo: 'FE', numero: '999999', monto: 1000 },
    { tipo: 'ND', numero: '55236', monto: 9999 },
  ], [inf], []);
  assert.deepEqual(a.map((x) => x.nivel), ['ok', 'aviso', 'aviso']);
  assert.match(a[0].texto, /FE 472911/);
  assert.match(a[1].texto, /FE 999999 no aparece en el informe de deuda/);
  assert.match(a[2].texto, /ND 55236: el correo indica \$ 9\.999 y el informe de deuda \$ 2\.455/);
});

test('carpeta de cada archivo según su ruta', () => {
  assert.equal(carpetas.carpetaDe('Aplicacion Empresa/correo.pdf'), 'Aplicacion Empresa');
  assert.equal(carpetas.carpetaDe('Todas/Cliente 1/correo.pdf'), 'Todas/Cliente 1');
  assert.equal(carpetas.carpetaDe('correo.pdf'), '');
});

// ---------- lector de PDF ----------
/** PDF mínimo: una fuente WinAnsi y otra Type0 con ToUnicode, contenido comprimido y una imagen. */
function pdfDePrueba() {
  const contenido = Buffer.from([
    'BT /F1 12 Tf 1 0 0 1 50 700 Tm (INFORME DE DEUDA AL02/12/2026) Tj ET',
    'BT /F1 10 Tf 1 0 0 1 50 680 Tm (RUT) Tj 1 0 0 1 100 680 Tm (11111111 - 1) Tj ET',
    'BT /F1 10 Tf 1 0 0 1 50 660 Tm [(Monto )-200(\\$)] TJ ET',
    'q 2 0 0 2 0 0 cm BT /F2 10 Tf 1 0 0 1 25 300 Tm <00010002> Tj ET Q',
    'q 300 0 0 100 50 400 cm /Im1 Do Q',
  ].join('\n'), 'latin1');
  const flate = zlib.deflateSync(contenido);
  const cmap = '/CIDInit /ProcSet findresource begin\nbegincmap\n2 beginbfchar\n<0001> <00F3>\n<0002> <006B>\nendbfchar\nendcmap';
  const pixeles = zlib.deflateSync(Buffer.alloc(2 * 2 * 3, 200));
  const objs = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R /F2 6 0 R >> /XObject << /Im1 9 0 R >> >> /Contents 4 0 R >>',
    { dict: `<< /Length ${flate.length} /Filter /FlateDecode >>`, datos: flate },
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
    '<< /Type /Font /Subtype /Type0 /BaseFont /X /Encoding /Identity-H /DescendantFonts [7 0 R] /ToUnicode 8 0 R >>',
    '<< /Type /Font /Subtype /CIDFontType2 /DW 500 >>',
    { dict: `<< /Length ${cmap.length} >>`, datos: Buffer.from(cmap, 'latin1') },
    { dict: `<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length ${pixeles.length} >>`, datos: pixeles },
  ];
  const partes = [Buffer.from('%PDF-1.4\n', 'latin1')];
  objs.forEach((o, i) => {
    if (typeof o === 'string') partes.push(Buffer.from(`${i + 1} 0 obj\n${o}\nendobj\n`, 'latin1'));
    else partes.push(Buffer.from(`${i + 1} 0 obj\n${o.dict}\nstream\n`, 'latin1'), o.datos, Buffer.from('\nendstream\nendobj\n', 'latin1'));
  });
  partes.push(Buffer.from('trailer << /Root 1 0 R >>\n%%EOF', 'latin1'));
  return new Uint8Array(Buffer.concat(partes));
}

test('lector de PDF: texto por líneas, fuentes con ToUnicode e imágenes', async () => {
  const doc = await pdfTexto.abrir(pdfDePrueba(), async (b) => new Uint8Array(zlib.inflateSync(b)));
  assert.equal(doc.paginas.length, 1);
  const lineas = pdfTexto.lineas(doc.paginas[0]).map((l) => l.texto);
  assert.deepEqual(lineas, ['INFORME DE DEUDA AL02/12/2026', 'RUT 11111111 - 1', 'Monto $', 'ók']);
  assert.deepEqual(doc.paginas[0].imagenes.map((i) => [i.num, Math.round(i.ancho), Math.round(i.alto)]), [[9, 300, 100]]);
  const im = await doc.imagen(9);
  assert.equal(im.ancho, 2);
  assert.equal(im.componentes, 3);
  assert.equal(im.datos.length, 12);
  const inf = carpetas.leerInformeDeuda(lineas);
  assert.equal(inf.fecha, '02/12/2026');
  assert.equal(carpetas.rutClave(inf.rut, inf.dv), '11111111-1');
});

test('lector de PDF: mapas ToUnicode con rangos', () => {
  const map = pdfTexto.leerCMap('beginbfrange\n<0010> <0012> <0041>\n<0020> <0021> [<0061> <0062>]\nendbfrange');
  assert.deepEqual([...map.entries()], [[16, 'A'], [17, 'B'], [18, 'C'], [32, 'a'], [33, 'b']]);
});
