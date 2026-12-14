// Ejecutar: node test/plantillas.test.js  (requiere `npm i xlsx` solo para la lectura de verificación)
const assert = require('assert'), fs = require('fs'), path = require('path');
const W = require('../xls-writer.js'), C = require('../conciliacion.js');
const dir = path.join(__dirname, '..', 'plantillas');

// 1) Reglas de la conciliación
const H = [null, 'Factura No. ', 'Modalidad importación', 'Modalidad ', 'Declaración de importación No.', 'Valor FOB'];
const impo = C.parseSheet([H,
  [null, 'F-1', 'Formal', 'C100', '482026000436390', 100.456],
  [null, null, 'Formal', 'C100', '482026000436391', 5],          // continuación: misma factura
  [null, 'G-7', 'Courier', 'C230', null, 20],                     // C2xx: documento = factura
  [null, 'NC 9', null, null, 'NC 9', -3],                         // nota crédito: excluida
  [null, 'Total ', null, null, 'Total ', 125]], 'impo');
assert.deepStrictEqual(impo.map(r => [r.documento, r.referencia, r.fob, r.incluir]),
  [['482026000436390', 'F-1', 100.46, true], ['482026000436391', 'F-1', 5, true], ['G-7', 'G-7', 20, true], ['NC 9', 'NC 9', -3, false]]);
// Dorison: "declaración / factura" en la misma celda
const dor = C.parseSheet([H, [null, null, 'Formal', 'C100', '482026000111222 / FV-88', 10], [null, null, 'Formal', 'C230', '482026000111223 / FV-89', 7]], 'impo');
assert.deepStrictEqual(dor.map(r => [r.documento, r.referencia]), [['482026000111222', 'FV-88'], ['FV-89', 'FV-89']]);
// Hojas por nombre
assert.deepStrictEqual(['Importaciones', 'IMPORTACIONES OCTUBRE', 'Importacines sep', 'Exportaciones (2)', 'Exportaciones nov', 'Base Im', 'Anexo conciliacion imp', 'Hoja2'].map(C.kindByName),
  ['impo', 'impo', 'impo', null, 'expo', null, null, null]);
const E = ['Factura No. ', 'Modalidad exportación', 'Declaración de exportación No.', 'Fecha declaración exportación', 'Valor FOB', 'Fletes', 'Seguros', 'Otros gastos'];
const expo = C.parseSheet([E, [2237, 'Definitiva', 6007786653066, 46301, 63043.1], [2297, 'Courrier', '2297', 46322, 530.4, 518.16, 0.22]], 'expo');
assert.deepStrictEqual(expo.map(r => [r.documento, r.referencia, r.fecha, r.fob, r.gastos]),
  [['6007786653066', '2237', 46301, 63043.1, null], ['2297', '2297', 46322, 530.4, 518.38]]);

// 1b) Variantes del encabezado de la declaración (RBCO, Franig/Refrimarket, Edgewell) y "Formulario" (Optima)
for (const col of ['No. Aceptación', 'Declaración de importación', 'Declaración']) {
  const A = [null, 'Factura No. ', 'Modalidad importación', col, 'Valor FOB'];
  assert.strictEqual(C.detectKind([['Factura', null, null, col], A]), 'impo', col);
  assert.deepStrictEqual(C.parseSheet([A, [null, 'F-1', 'Formal', '482026000436390', 10]], 'impo').map(r => r.documento), ['482026000436390'], col);
}
assert.strictEqual(C.detectKind([['Factura', 'Declaración de importación'], ['Cons', 'Proveedor']]), null); // fila de grupo, no encabezado
const F = ['Factura No. ', 'Modalidad exportación', 'Declaración de exportación No.', 'Formulario', 'Fecha declaración exportación', 'Valor FOB'];
assert.deepStrictEqual(C.parseSheet([F, ['FEX2598', 'Definitiva', 'FEX2598', '928-591581', 45967, 6041]], 'expo').map(r => [r.documento, r.referencia, r.incluir]),
  [['928-591581', 'FEX2598', true]]);

// 1c) Elección de hoja: del mes del archivo > con filas > nombre exacto; título de otro mes resta
const S = (name, n, titulo) => ({name, aoa: [[null, titulo || null]], rows: Array(n).fill({})});
const OCT = 'Cabarria - Importaciones y Exportaciones Octubre 2026.xlsx';
assert.strictEqual(C.pickSheet([S('Importaciones', 45, 'Marzo 2026'), S('Importaciones Octubre', 13, 'Octubre 2026')], 'impo', OCT), 'Importaciones Octubre');
assert.strictEqual(C.pickSheet([S('Importaciones', 0, 'Enero 2025'), S('Importaciones ', 1, 'Octubre 2026')], 'impo', OCT), 'Importaciones ');
assert.strictEqual(C.pickSheet([S('Exportaciones', 170, 'Marzo 2026'), S('Exportaciones Septiembre', 34, 'Octubre 2026')], 'expo', OCT), 'Exportaciones Septiembre');
assert.strictEqual(C.pickSheet([S('Base Im', 0), S('Hoja2', 56, 'Abril 2024')], 'impo', OCT), 'Base Im');       // hoja vieja de otro mes
assert.strictEqual(C.pickSheet([S('Importaciones', 33, 'Marzo 2025'), S('MOV 17', 13)], 'impo', OCT), 'Importaciones'); // título sin actualizar
assert.strictEqual(C.pickSheet([S('Hoja2', 5), S('Importaciones', 5)], 'impo', 'x.xlsx'), 'Importaciones');

// 2) Escritura: fuera de las filas de datos todo queda igual a la plantilla
for (const [file, kind, rows] of [['PlantillaDI.xls', 'impo', impo], ['PlantillaDEX.xls', 'expo', Array(80).fill(expo).flat()]]) {
  const tpl = fs.readFileSync(path.join(dir, file)), out = W.fillTemplate(tpl, C.toTemplateRows(rows, kind));
  const strip = recs => recs.filter(r => ![0x208, 0xD7, 0x20B, 0x200, 0xFC, 0x3C, 0xFF, 0x85, 0x203, 0xFD, 0xBD, 0x27E].includes(r.t)).map(r => r.t + ':' + Buffer.from(r.body).toString('hex'));
  const a = W.parseRecords(W.cfbRead(new Uint8Array(tpl), 'Workbook')), b = W.parseRecords(W.cfbRead(out, 'Workbook'));
  assert.deepStrictEqual(strip(b), strip(a), file + ': registros de formato alterados');
  // INDEX apunta a cada DBCELL y BOUNDSHEET al BOF de la hoja
  const at = o => b.find(r => r.off === o);
  const idx = b.find(r => r.t === 0x20B).body, n = (idx.length - 16) / 4;
  for (let i = 0; i < n; i++) assert.strictEqual(at(Buffer.from(idx).readUInt32LE(16 + 4 * i)).t, 0xD7);
  assert.strictEqual(at(Buffer.from(b.find(r => r.t === 0x85).body).readUInt32LE(0)).t, 0x809);
  try {
    const X = require('xlsx'), ws = X.read(out).Sheets[X.read(out).SheetNames[0]];
    assert.strictEqual(X.utils.sheet_to_json(ws).length, C.toTemplateRows(rows, kind).length);
  } catch (e) { if (e.code !== 'MODULE_NOT_FOUND') throw e; }
}
console.log('ok');
