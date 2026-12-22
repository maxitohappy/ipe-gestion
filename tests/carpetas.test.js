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

test('formato del archivo y archivos que no se leen', () => {
  assert.equal(carpetas.formato('MAYOR AUX.xlsx'), 'excel');
  assert.equal(carpetas.formato('DEVENGO FEE 1.PDF'), 'pdf');
  assert.equal(carpetas.formato('captura.png'), 'imagen');
  assert.equal(carpetas.formato('oficio.docx'), 'otro');
  assert.ok(carpetas.ignorar('carpeta/~$MAYOR.xlsx'));
  assert.ok(!carpetas.ignorar('carpeta/MAYOR.xlsx'));
  assert.deepEqual(carpetas.separarRut('11.111.111-k'), { rut: '11111111', dv: 'K' });
  assert.deepEqual(carpetas.separarRut(11111111, 1), { rut: '11111111', dv: '1' });
});

test('devengo e informe de deuda en Excel', () => {
  const dev = carpetas.devengoDesdeAoa([
    ['Devengaciones'],
    ['RUT', 'Razón Social', 'Docto', 'Número', 'Emisión', 'Vencimiento', 'Devengado', 'Saldo', 'Estado'],
    ['11.111.111-1', 'EMPRESA FICTICIA', 'FEE', 472911, new Date(2026, 10, 10), '27/11/2026', 251390, 251390, 'AUTORIZADA'],
    ['11.111.111-1', 'EMPRESA FICTICIA', 'ND', 55236, '', '', 2455, 0, 'PAGADA'],
    ['', '', '', '', '', 'TOTAL', 253845, 251390, ''],
  ]);
  assert.equal(dev.length, 2);
  assert.deepEqual(dev[0], { rut: '11111111', dv: '1', razon: 'EMPRESA FICTICIA', docto: 'FEE', numero: '472911', emision: '10-11-2026', vencimiento: '27-11-2026', devengado: 251390, saldo: 251390, estado: 'AUTORIZADA' });
  const inf = carpetas.informeDesdeAoa([
    ['INFORME DE DEUDA AL 02/12/2026'], ['RUT 11.111.111-1'],
    ['Unidad', 'N° Docto', 'T/D', 'F. Vcto', 'Monto', 'Total'],
    [1101, 55236, 'ND', '30-11-2026', 2455, 2455],
    ['TOTAL', '', '', '', 2455, 2455],
  ]);
  assert.equal(carpetas.rutClave(inf.rut, inf.dv), '11111111-1');
  assert.equal(inf.fecha, '02/12/2026');
  assert.equal(inf.documentos.length, 1);
  assert.equal(inf.total, 2455);
  assert.ok(inf.totalLeido);
});

test('lecturas de Claude: Mayor Aux como tabla del Excel IPE, devengo e informe', () => {
  const parser = require('../js/parser.js');
  const aoa = carpetas.mayorDesdeLectura({
    rut_cliente: '11.111.111-1', razon_social: 'EMPRESA FICTICIA',
    movimientos: [
      { cf: '51', doc: 'efe', nro: '100', tipo: 'I', comprob: '7', fecha: '05-01-2026', glosa: 'Pago', debe: 0, haber: 500, saldo: 500, naturaleza: 'ACREEDOR' },
      { cf: '51', doc: 'EFE', nro: '101', tipo: 'I', comprob: '8', fecha: '06-01-2026', glosa: '', debe: 20, haber: 0, saldo: -20, naturaleza: '' },
    ],
  });
  const { rows } = parser.parseAoa(aoa);
  assert.equal(rows.length, 2);
  assert.equal(rows[0].rutFmt, '11.111.111-1');
  assert.equal(rows[0].doc, 'EFE');
  assert.equal(rows[0].saldo, 500);
  assert.equal(rows[1].naturaleza, 'DEUDOR');
  const dev = carpetas.devengoDesdeLectura({ documentos: [{ rut: '11111111-1', razon_social: 'X', docto: 'fee', numero: 'N° 472911', emision: '', vencimiento: '', devengado: 10, saldo: 10, estado: '' }] });
  assert.equal(dev[0].numero, '472911');
  assert.equal(dev[0].docto, 'FEE');
  const inf = carpetas.informeDesdeLectura({ rut_cliente: '22.222.222-2', cliente: 'Y', fecha: '', documentos: [], total_deuda: 0, observaciones: '' });
  assert.equal(inf.total, 0);
  assert.ok(inf.totalLeido);
  assert.match(carpetas.aoaTexto([['a', 'b;c'], ['', ''], [new Date(2026, 0, 2), 3]]), /^a;b c\n02-01-2026;3$/);
});

test('aplicación: devengo con saldo contra el Mayor Aux', () => {
  const devengos = [
    { docto: 'FEE', numero: '472911', saldo: 19000 },
    { docto: 'ND', numero: '55236', saldo: 0 },
  ];
  const ok = carpetas.revisarAplicacion({ rut: '11111111-1', mayores: ['MAYOR.xlsx'], devengos, saldo: 19000 });
  assert.equal(carpetas.veredicto('aplicar', ok).texto, 'Lista para aplicar · revisar avisos');
  assert.ok(ok.some((c) => /Sin saldo en el devengo.*ND 55236/.test(c.texto)));
  const sobra = carpetas.revisarAplicacion({ rut: '11111111-1', mayores: ['MAYOR.xlsx'], devengos: devengos.slice(0, 1), saldo: 19922 });
  assert.ok(sobra.some((c) => c.nivel === 'aviso' && /quedan \$ 922 sin aplicar/.test(c.texto)));
  const exacta = carpetas.revisarAplicacion({ rut: '11111111-1', mayores: ['MAYOR.xlsx'], devengos: devengos.slice(0, 1), saldo: 19000 });
  assert.equal(carpetas.veredicto('aplicar', exacta).texto, 'Lista para aplicar');
  const sinDevengo = carpetas.revisarAplicacion({ rut: '11111111-1', mayores: ['MAYOR.xlsx'], devengos: [], saldo: 100 });
  assert.equal(carpetas.veredicto('aplicar', sinDevengo).texto, 'Faltan antecedentes');
});

test('devolución: procede solo si el informe de deuda está en $0', () => {
  const base = { mayores: ['MAYOR.xlsx'], saldo: 22557 };
  const procede = carpetas.revisarDevolucion({ ...base, rut: '22222222-2', informes: [carpetas.leerInformeDeuda(INFORME_SIN_DEUDA)] });
  assert.equal(carpetas.veredicto('devolver', procede).texto, 'Procede devolución');
  const conDeuda = carpetas.revisarDevolucion({ ...base, rut: '11111111-1', informes: [carpetas.leerInformeDeuda(INFORME_CON_DEUDA)] });
  assert.equal(carpetas.veredicto('devolver', conDeuda).texto, 'No procede la devolución');
  assert.match(conDeuda[0].texto, /deuda por \$ 263\.684/);
  const sinInforme = carpetas.revisarDevolucion({ ...base, rut: '11111111-1', informes: [] });
  assert.equal(carpetas.veredicto('devolver', sinInforme).texto, 'Faltan antecedentes');
  const otroRut = carpetas.revisarDevolucion({ ...base, rut: '11111111-1', informes: [carpetas.leerInformeDeuda(INFORME_SIN_DEUDA)] });
  assert.ok(otroRut.some((c) => c.nivel === 'error' && /otro RUT/.test(c.texto)));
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
