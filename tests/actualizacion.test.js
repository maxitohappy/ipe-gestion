// Pruebas de la actualización de "Gestión realizada" desde el Excel de un responsable.
const test = require('node:test');
const assert = require('node:assert/strict');
const parser = require('../js/parser.js');
const act = require('../js/actualizacion.js');

const ENC = ['Responsable', 'C.F.', 'COD. AUX.', 'DV', 'RAZÓN SOCIAL', 'DOC.', 'NRO.', 'COMPROB.', 'SALDO', 'Gestión realizada '];
const fila = (resp, rut, doc, nro, comprob, gestion, razon = 'EMPRESA') => [resp, '51', rut, '1', razon, doc, nro, comprob, 100, gestion];
const registros = (filas, inicio) => {
  const aoa = [ENC, ...filas];
  return act.registros(aoa, parser.parseAoa(aoa), inicio);
};

test('registros: fila y columna reales de Excel según el inicio del rango', () => {
  const r = registros([fila('Yanina', '111', 'EFE', '1', '10', 'texto\ncon salto')], { fila: 2, col: 1 });
  assert.equal(r.col, 'K'); // columna 10 de la hoja + 1 por empezar en B
  assert.equal(r.rows[0].fila, 4); // encabezado en la fila 3, dato en la 4
  assert.equal(r.rows[0].gestionTexto, 'texto\ncon salto'); // texto original, sin colapsar
  assert.throws(() => act.registros([['RAZÓN SOCIAL', 'SALDO', 'COD. AUX.', 'DV', 'DOC.', 'NRO.'], ['X', 1, '1', '1', 'EFE', '1']],
    parser.parseAoa([['RAZÓN SOCIAL', 'SALDO', 'COD. AUX.', 'DV', 'DOC.', 'NRO.'], ['X', 1, '1', '1', 'EFE', '1']])), /Gestión realizada/);
});

test('emparejar: solo el responsable elegido, por COD. AUX. + DOC. + NRO.', () => {
  const destino = registros([
    fila('Yanina', '111', 'EFE', '1', '10', '1) antes'),
    fila(' YANINA ', '222', 'EFE', '2', '20', '1) antes'), // mayúsculas y espacios
    fila('Daniela', '333', 'EFE', '3', '30', '1) de Daniela'),
    fila('Yanina', '444', 'EFE', '4', '40', '1) sin par'),
    fila('Yanina', '555', 'EFE', '5', '50', '1) igual'),
    fila('Yanina', '666', 'EFE', '6', '60', '1) se mantiene'),
  ]).rows;
  const origen = registros([
    fila('Yanina', '111', 'EFE', '1', '99', '1) antes 2) nuevo'), // otro comprobante: basta el documento
    fila('Yanina', '222', 'EFE', '2', '20', '1) antes 2) otro'),
    fila('Yanina', '333', 'EFE', '3', '30', '1) no debe copiarse'),
    fila('Yanina', '555', 'EFE', '5', '50', '1)  igual'),
    fila('Yanina', '666', 'EFE', '6', '60', '   '),
  ]).rows;
  const r = act.emparejar(destino, origen, 'Yanina');
  assert.equal(r.total, 5);
  assert.deepEqual(r.cambios.map((c) => [c.destino.rut, c.nuevo]), [['111', '1) antes 2) nuevo'], ['222', '1) antes 2) otro']]);
  assert.deepEqual(r.sinPar.map((d) => d.rut), ['444']);
  assert.deepEqual(r.iguales.map((c) => c.destino.rut), ['555']); // solo difiere en espacios
  assert.deepEqual(r.vacios.map((c) => c.destino.rut), ['666']); // vacío en el actualizado: no se borra
  assert.equal(act.emparejar(destino, origen, 'Fabián').total, 0);
});

test('emparejar: documento repetido se distingue por comprobante', () => {
  const destino = registros([
    fila('Yanina', '777', 'NBCH', '9', '100', ''),
    fila('Yanina', '777', 'NBCH', '9', '101', ''),
    fila('Yanina', '888', 'EFE', '8', '300', ''),
    fila('Yanina', '888', 'EFE', '8', '301', ''),
    fila('Yanina', '999', 'EFE', '7', '500', ''),
  ]).rows;
  const origen = registros([
    fila('Yanina', '777', 'NBCH', '9', '101', 'gestión B'),
    fila('Yanina', '777', 'NBCH', '9', '100', 'gestión A'),
    fila('Yanina', '888', 'EFE', '8', '300', 'igual'), // misma gestión en ambas filas: no es ambiguo
    fila('Yanina', '888', 'EFE', '8', '305', 'igual'),
    fila('Yanina', '999', 'EFE', '7', '600', 'X'),
    fila('Yanina', '999', 'EFE', '7', '601', 'Y'), // distinta gestión y ningún comprobante coincide
  ]).rows;
  const r = act.emparejar(destino, origen, 'yanina');
  assert.deepEqual(r.cambios.map((c) => [c.destino.comprob, c.nuevo]), [['100', 'gestión A'], ['101', 'gestión B'], ['300', 'igual'], ['301', 'igual']]);
  assert.deepEqual(r.ambiguos.map((d) => d.comprob), ['500']);
});

test('responsables: ordenados por cantidad, sin vacíos y sin distinguir tildes', () => {
  const rows = [{ responsable: 'Daniela' }, { responsable: 'Fabián' }, { responsable: 'FABIAN' }, { responsable: '' }, { responsable: 'Fabián ' }];
  assert.deepEqual(act.responsables(rows).map((r) => [r.nombre, r.n]), [['Fabián', 3], ['Daniela', 1]]);
});

test('escribirCeldas: reemplaza, completa celdas vacías e inserta en orden, conservando el resto', () => {
  const xml = '<sheetData>' +
    '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" s="5" t="s"><v>1</v></c></row>' +
    '<row r="2" spans="1:3"><c r="A2"><f>B2+1</f><v>3</v></c><c r="C2" s="7"/></row>' +
    '<row r="3"><c r="A3" t="s"><v>2</v></c><c r="D3"><v>9</v></c></row>' +
    '<row r="4"><c r="A4"><v>1</v></c></row>' +
    '<row r="5"/>' +
    '</sheetData>';
  const r = act.escribirCeldas(xml, [
    { fila: 1, col: 'C', valor: 'nuevo & <texto>' },
    { fila: 2, col: 'C', valor: 'en celda vacía' },
    { fila: 3, col: 'C', valor: 'insertada antes de D' },
    { fila: 4, col: 'C', valor: 'al final' },
    { fila: 5, col: 'C', valor: 'fila sin celdas' },
    { fila: 9, col: 'C', valor: 'no existe' },
  ]);
  assert.equal(r.escritas, 5);
  assert.deepEqual(r.faltantes, [9]);
  assert.ok(r.xml.includes('<c r="C1" s="5" t="inlineStr"><is><t xml:space="preserve">nuevo &amp; &lt;texto&gt;</t></is></c>'));
  assert.ok(r.xml.includes('<c r="A2"><f>B2+1</f><v>3</v></c><c r="C2" s="7" t="inlineStr">')); // fórmula intacta
  assert.ok(r.xml.includes('<c r="A3" t="s"><v>2</v></c><c r="C3" t="inlineStr"><is><t xml:space="preserve">insertada antes de D</t></is></c><c r="D3"><v>9</v></c>'));
  assert.ok(r.xml.includes('<row r="4"><c r="A4"><v>1</v></c><c r="C4" t="inlineStr">'));
  assert.ok(r.xml.includes('<row r="5"><c r="C5" t="inlineStr"><is><t xml:space="preserve">fila sin celdas</t></is></c></row>'));
  assert.ok(r.xml.includes('<c r="A1" t="s"><v>0</v></c>'));
});

test('escribirCeldas: columnas de dos letras y filas que empiezan igual (S1 / S10)', () => {
  const xml = '<row r="1"><c r="S1" t="s"><v>1</v></c></row><row r="10"><c r="S10" t="s"><v>2</v></c><c r="AA10"><v>5</v></c></row>';
  const r = act.escribirCeldas(xml, [{ fila: 10, col: 'S', valor: 'diez' }]);
  assert.ok(r.xml.startsWith('<row r="1"><c r="S1" t="s"><v>1</v></c></row>'));
  assert.ok(r.xml.includes('<c r="S10" t="inlineStr"><is><t xml:space="preserve">diez</t></is></c><c r="AA10">'));
  const r2 = act.escribirCeldas(xml, [{ fila: 10, col: 'Z', valor: 'z' }]);
  assert.ok(r2.xml.includes('<c r="S10" t="s"><v>2</v></c><c r="Z10" t="inlineStr"><is><t xml:space="preserve">z</t></is></c><c r="AA10">'));
  assert.equal(act.colLetras(19), 'S');
  assert.equal(act.colLetras(27), 'AA');
  assert.equal(act.colNum('AA'), 27);
});

test('rutaHoja: ubica el archivo interno por el nombre de la hoja (con espacios y entidades)', () => {
  const wb = '<sheets><sheet name="Mayor" sheetId="1" r:id="rId1"/><sheet name="CF.0 al 07 de octubre " sheetId="2" r:id="rId2"/><sheet name="A &amp; B" sheetId="3" r:id="rId3"/></sheets>';
  const rels = '<Relationships><Relationship Id="rId2" Type="x/worksheet" Target="worksheets/sheet2.xml"/>' +
    '<Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId3" Type="x" Target="/xl/worksheets/sheet9.xml"/></Relationships>';
  assert.equal(act.rutaHoja(wb, rels, 'CF.0 al 07 de octubre '), 'xl/worksheets/sheet2.xml');
  assert.equal(act.rutaHoja(wb, rels, 'A & B'), 'xl/worksheets/sheet9.xml');
  assert.throws(() => act.rutaHoja(wb, rels, 'CF.0 al 07 de octubre'), /No se encontró la hoja/);
});
