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
const E = ['Factura No. ', 'Modalidad exportación', 'Declaración de exportación No.', 'Fecha declaración exportación', 'Valor FOB', 'Fletes', 'Seguros', 'Otros gastos'];
const expo = C.parseSheet([E, [2237, 'Definitiva', 6007786653066, 46301, 63043.1], [2297, 'Courrier', '2297', 46322, 530.4, 518.16, 0.22]], 'expo');
assert.deepStrictEqual(expo.map(r => [r.documento, r.referencia, r.fecha, r.fob, r.gastos]),
  [['6007786653066', '2237', 46301, 63043.1, null], ['2297', '2297', 46322, 530.4, 518.38]]);

// DEX para Akountik: FOB y gastos como texto con punto decimal (como número o con coma, 1132.83 se lee como 113.283)
assert.deepStrictEqual(C.toTemplateRows(expo, 'expo').map(r => [r[3].v, r[4] && r[4].v]), [['63043.10', null], ['530.40', '518.38']]);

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
assert.strictEqual(C.pickSheet([S('Importaciones', 33, 'Marzo 2025'), S('IMPORTACIONES ', 3, 'Octubre 2026')], 'impo', OCT), 'IMPORTACIONES ');
assert.strictEqual(C.pickSheet([S('Exportaciones', 1, 'Enero 2019')], 'expo', OCT), '');                 // plantilla vieja: ninguna
assert.strictEqual(C.pickSheet([S('Impotacion  (2)', 1, 'Octubre 2026'), S('Impotacion ', 9, 'Octubre 2026')], 'impo', OCT), 'Impotacion ');

// 1d) Solo hojas Importaciones / Exportaciones
assert.deepStrictEqual(['Importaciones ', 'IMPORTACIONES OCTUBRE', 'Impotacion  (2)', 'Importación', 'Eportaciones', 'Exportacion', 'Hoja2', 'Base Im', 'Anexo conciliacion imp'].map(C.sheetKind),
  ['impo', 'impo', 'impo', 'impo', 'expo', 'expo', null, null, null]);

// ZF: documento = factura (Franig), aunque venga una DIM
assert.deepStrictEqual(C.parseSheet([H, [null, 'FGZ-024-2', 'Formal', 'ZF', 'FGZ-024-2', 57606.33], [null, 'FGZ-9', 'Formal', 'ZF', '352026000259297', 5]], 'impo').map(r => [r.documento, r.incluir, r.nota]),
  [['FGZ-024-2', true, 'ZF: documento = factura'], ['FGZ-9', true, 'ZF: documento = factura']]);

// Hojas ocultas: no se leen (Baika EUR)
assert.deepStrictEqual(C.visibleSheets({ SheetNames: ['Exportaciones', 'Exportaciones (2)', 'Importaciones'], Workbook: { Sheets: [{ Hidden: 1 }, { Hidden: 0 }, { Hidden: 2 }] } }), ['Exportaciones (2)']);
assert.deepStrictEqual(C.visibleSheets({ SheetNames: ['Importaciones'] }), ['Importaciones']);

// Diferencias calculadas debajo del total: no son declaraciones
assert.deepStrictEqual(C.parseSheet([E, [2237, 'Definitiva', 6007786653066, 46301, 63043.1], [null, null, 0.13000000000101863], [null, null, -5842.700000000001]], 'expo').map(r => r.documento), ['6007786653066']);

// 1e) Casos de octubre 2026
const I = ['Cons', 'Proveedor', 'Factura No. ', 'Valor FOB Factura', 'Modalidad importación', 'Modalidad', 'Declaración de importación No.', 'Valor FOB'];
const dor = C.parseSheet([I, ['00004', 'COROT', 'CSL202601', 130000, 'Formal', 'C200', '032026001115322 / CSL202601', 3250]], 'impo');
assert.deepStrictEqual(dor.map(r => [r.documento, r.referencia, r.incluir]), [['CSL202601', 'CSL202601', true]]); // C2xx: siempre la factura
const sin = C.parseSheet([I, ['00001', 'NY BLOWER', '16408INV', 16817.2, 'Formal', null, null, null], [null, null, null, 16817.2, null, null, null, 0],
  [null, null, null, null, null, null, 28470.02, 10000], [null, null, null, null, 'Valor extracto', null, 136976.75, null]], 'impo');
assert.deepStrictEqual(sin.map(r => [r.documento, r.referencia, r.fob, r.incluir]), [['', '16408INV', 16817.2, false]]); // anticipo visible; totales y cálculos no
const gap = C.parseSheet([I, ['00005', 'X', 'F1', 1, 'Formal', 'C100', '482026000367562', 1]].concat(Array(12).fill([]), [I, ['00001', 'X', 'F0', 1, 'Formal', 'C100', '482026000259799', 1]]), 'impo');
assert.deepStrictEqual(gap.map(r => r.documento), ['482026000367562']); // tablas viejas guardadas más abajo
const cur = C.parseSheet([I, ['00002', 'BOSCH', '4000045936', 27.6, 'Currier', 'Currier', '4000045936', 27.6]], 'impo');
assert.deepStrictEqual(cur.map(r => [r.incluir, r.nota]), [[true, 'Courier: documento = factura']]);
const curDim = C.parseSheet([I, ['00003', 'BOSCH', 'F-77', 27.6, 'Courrier', 'Courrier', '032026001115322', 27.6], ['00004', 'BOSCH', 'F-78', 10, 'C200', '', '032026001115323', 10]], 'impo');
assert.deepStrictEqual(curDim.map(r => [r.documento, r.incluir]), [['F-77', true], ['F-78', true]]); // Courier / C2xx con DIM en la columna: factura
// Nombres reales de las columnas de modalidad (Dorison, Amarey, JVC, Hydrocare / RBCO / Motorola)
for (const [m1, m2] of [['Modal', 'Modalidad de importación'], ['Modalidad importación', 'Modalidad importación'], ['Modalidad', 'Modalidad']]) {
  const M = ['Cons', 'Proveedor', 'Factura No.', m1, m2, 'Declaración de importación No.', 'Valor FOB'];
  assert.deepStrictEqual(C.parseSheet([M, ['1', 'X', 'F-1', 'Formal', 'C200', '032026001115322', 5], ['2', 'X', 'F-2', 'Formal', 'C100', '032026001115323', 6], ['3', 'X', 'F-3', 'Courier', 'Courier', '032026001115324', 7]], 'impo')
    .map(r => r.documento), ['F-1', '032026001115323', 'F-3'], m2);
}
const bos = C.parseSheet([['Consecutivo', 'Compañía', 'Facturas', 'DIM', 'Modalidad', 'Valor FOB', 'Valor Fletes'],
  ['00006', 'UROLOGY', 'F260014', 32026001286999, 'C200', 3876, 114], ['00006', 'UROLOGY', 'F260012', null, null, 2053, 114], [null, null, null, null, null, 5929, 228]], 'impo');
assert.deepStrictEqual(bos.map(r => [r.documento, r.referencia, r.fob]), [['F260014', 'F260014', 3876], ['F260012', 'F260012', 2053]]); // Boston: C200 = factura, también en la fila combinada
const gem = C.parseSheet([['Movimiento 13'], ['Dto', 'Número', 'Valor USD', 'Detalle', 'Fob', 'Flete y seguro', 'Total', 'Guía'],
  ['FC', 1348480, 51307.4, 'Mercancia', 51307.4, 0, 51307.4, '23003512456'], ['ND', 3211266, 9162.36, 'ND GASTOS', null, 9162.36, 9162.36, '23003559625']], 'impo');
assert.deepStrictEqual(gem.map(r => [r.documento, r.referencia, r.fob, r.incluir]), [['1348480', '1348480', 51307.4, true], ['3211266', '3211266', null, false]]); // In Bond Gemma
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
