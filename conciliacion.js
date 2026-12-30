/* Lee las hojas de Importaciones / Exportaciones de la conciliación y arma las filas de las plantillas. */
(function (root) {
  'use strict';
  var HEAD = { impo: 'declaracion de importacion no', expo: 'declaracion de exportacion no' };
  // Otros nombres de la columna de la declaración; solo cuentan en la fila de encabezado (la que tiene la columna de factura)
  var ALT = { impo: ['declaracion de importacion', 'no aceptacion', 'declaracion', 'dim'], expo: ['declaracion de exportacion', 'declaracion'] };
  var MOD = { impo: 'modalidad importacion', expo: 'modalidad exportacion' };
  var MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  var GAP = 10; // filas vacías seguidas que separan la conciliación del mes de tablas viejas guardadas más abajo

  function norm(v) { return String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }
  function txt(v) { return v == null ? '' : String(v).trim(); }
  function num(v) { return typeof v === 'number' && isFinite(v) ? v : null; }
  function round2(v) { return Math.round(v * 100) / 100; }
  function digits(s) { return s.replace(/\D/g, '').length; }
  // ¿Parece número de declaración / formulario? (9 o más dígitos y a lo sumo 2 letras; un decimal como 0.1300000000010 es un cálculo)
  function looksDecl(s) { return digits(s) >= 9 && !/^-?\d+\.\d+(e-?\d+)?$/i.test(s) && s.replace(/[^a-z]/gi, '').length <= 2; }
  function first(n, names) { for (var i = 0; i < names.length; i++) { var j = n.indexOf(names[i]); if (j >= 0) return j; } return -1; }

  // Tipo según el nombre de la hoja: solo cuentan las que se llaman Importaciones / Exportaciones (con o sin mes)
  function sheetKind(name) {
    var n = norm(name);
    return /^imp?o?r?tac/.test(n) ? 'impo' : /^e?x?portac/.test(n) ? 'expo' : null;
  }

  // Hojas a la vista en Excel: las ocultas son meses viejos o borradores y no se leen
  function visibleSheets(wb) {
    var info = (wb.Workbook && wb.Workbook.Sheets) || [];
    return wb.SheetNames.filter(function (n, i) { return !(info[i] && info[i].Hidden); });
  }

  // Formato In Bond Gemma: Dto | Número | Valor USD | Detalle | Fob | ... | Guía (no trae declaración: el documento es la factura)
  function gemaCol(n) { return n.indexOf('numero') >= 0 && n.indexOf('fob') >= 0 && first(n, ['dto', 'documento']) >= 0 && n.indexOf('guia') >= 0 ? n.indexOf('numero') : -1; }

  // Columna de la declaración en una fila normalizada, o -1 si la fila no es encabezado de ese tipo
  function headCol(n, kind) {
    var d = n.indexOf(HEAD[kind]);
    if (d >= 0) return d;
    if (kind === 'impo' && gemaCol(n) >= 0) return gemaCol(n);
    if (first(n, ['factura no', 'facturas']) < 0) return -1;
    for (var i = 0; i < ALT[kind].length; i++) {
      var a = ALT[kind][i], j = n.indexOf(a);
      // "Declaración de importación No. y/o factura exógena" y similares
      if (j < 0 && a.indexOf(' ') > 0) for (var k = 0; k < n.length && j < 0; k++) if (n[k].indexOf(a + ' ') === 0) j = k;
      // "Declaración", "No. Aceptación" o "DIM" a secas no dicen el tipo: lo confirma la modalidad o que no haya columna de exportación
      if (j >= 0 && (a.indexOf(kind === 'impo' ? 'importacion' : 'exportacion') >= 0 || n.indexOf(MOD[kind]) >= 0 || (a === 'dim' && n.indexOf(MOD.expo) < 0))) return j;
    }
    return -1;
  }

  // Tipo de hoja según el encabezado de la declaración
  function detectKind(aoa) {
    for (var i = 0; i < aoa.length; i++) {
      var n = (aoa[i] || []).map(norm);
      if (headCol(n, 'impo') >= 0) return 'impo';
      if (headCol(n, 'expo') >= 0) return 'expo';
    }
    return null;
  }

  function mapCols(n, d, kind) {
    var after = function (name) { for (var i = d + 1; i < n.length; i++) if (n[i] === name) return i; return -1; };
    var gema = gemaCol(n) === d, fob = after('valor fob');
    return {
      cons: first(n, ['cons', 'consecutivo']), fact: gema ? d : first(n, ['factura no', 'facturas']), doc: d,
      fob: fob >= 0 ? fob : after('fob'), fobFact: n.indexOf('valor fob factura'),
      party: first(n, ['proveedor', 'cliente', 'compania']),
      // "Modal", "Modalidad", "Modalidad importación", "Modalidad de importación"... (suelen ser dos: Formal/Courier y C1xx/C2xx)
      mods: n.reduce(function (a, x, i) { if (/^modal/.test(x)) a.push(i); return a; }, []), fecha: after('fecha declaracion exportacion'), form: after('formulario'),
      gastos: [after('fletes'), after('seguros'), after('otros gastos')],
      carry: n[d] === 'dim', // Boston: la DIM viene combinada y solo aparece en la primera factura
      gema: gema
    };
  }

  /* Devuelve [{cons, documento, referencia, fecha, fob, gastos, modalidad, incluir, nota, fila}] */
  function parseSheet(aoa, kind) {
    var cols = null, lastRef = '', lastDoc = '', lastMods = [], blank = 0, out = [];
    for (var i = 0; i < aoa.length; i++) {
      var row = aoa[i] || [], n = row.map(norm);
      if (!n.some(Boolean)) { if (cols && ++blank >= GAP) break; continue; }
      blank = 0;
      var d = headCol(n, kind);
      if (d >= 0) { cols = mapCols(n, d, kind); lastRef = ''; lastDoc = ''; lastMods = []; continue; }
      if (!cols) continue;
      var cell = function (c) { return c >= 0 ? row[c] : null; };
      var fact = txt(cell(cols.fact)), doc = txt(cell(cols.doc));
      if (/^total/i.test(fact) || /^total/i.test(doc)) { lastRef = ''; lastDoc = ''; lastMods = []; continue; }
      if (fact) lastRef = fact;
      var ref = fact || lastRef; // filas de continuación (varias declaraciones para una factura)
      var mods = cols.mods.map(function (c) { return txt(cell(c)); }).filter(Boolean);
      // Boston: la DIM (y su modalidad) viene combinada y solo aparece en la primera factura
      if (cols.carry) { if (!doc && fact) { doc = lastDoc; if (!mods.length) mods = lastMods; } else if (doc) { lastDoc = doc; lastMods = mods; } }
      var modalidad = mods.join(' · ');
      var courier = /c[ou]u?r+i?er/i.test(modalidad); // Courier, Courrier, Currier
      // "declaración / factura" en la misma celda: se toma la declaración
      if (doc.indexOf('/') >= 0) { var part = doc.split('/').map(function (x) { return x.trim(); }).filter(looksDecl)[0]; if (part) doc = part; }
      // Modalidad C2xx, Courier o ZF: el documento siempre es la factura, aunque la columna traiga la DIM
      var c2 = kind === 'impo' ? mods.filter(function (m) { return /^c\s*2/i.test(m); })[0] : '';
      var zf = cols.form < 0 && /\bz\.?\s?f\b|zona\s+franca/i.test(modalidad); // zona franca: misma regla, salvo en hojas con columna "Formulario" (Optima)
      if (c2 || courier || zf) doc = ref || doc;
      var form = txt(cell(cols.form)), byForm = !c2 && !courier && /\d{5}/.test(form); // zona franca: el número va en "Formulario"
      if (byForm) doc = form;
      var cons = txt(cell(cols.cons)), party = txt(cell(cols.party));
      // Filas sueltas debajo de la tabla (cálculos, "Valor extracto", "DIF"...): sin consecutivo, tercero ni factura
      if (!cons && !party && !fact && !/formal|definitiva|c[ou]u?r+i?er|\bc\d{3}\b|\bzf\b/i.test(modalidad) && !byForm && !cols.gema && !looksDecl(doc)) continue;
      // DIM guardada como número en Excel: pierde el 0 inicial (14 dígitos en vez de 15)
      var pad = kind === 'impo' && /^\d{14}$/.test(doc);
      if (pad) doc = '0' + doc;
      if (!doc) {
        // Factura o anticipo sin declaración todavía: se muestra para revisión, no va a la plantilla
        var fobF = num(cell(cols.fobFact));
        if (((cons || party) && (fact || fobF)) || (/anticip/i.test(fact) && fobF))
          out.push({ cons: cons, documento: '', referencia: ref, fob: fobF == null ? null : round2(fobF),
            modalidad: modalidad, incluir: false, nota: 'Sin declaración (anticipo o pendiente)', fila: i + 1 });
        continue;
      }
      var fob = num(cell(cols.fob)), r = {
        cons: cons, documento: doc, referencia: ref, fob: fob == null ? null : round2(fob),
        modalidad: modalidad, incluir: true, nota: '', fila: i + 1
      };
      if (kind === 'expo') {
        var f = cell(cols.fecha);
        r.fecha = num(f);
        var g = cols.gastos.reduce(function (a, c) { return a + (num(cell(c)) || 0); }, 0);
        r.gastos = g ? round2(g) : null;
        if (r.fecha == null) r.nota = 'Sin fecha de declaración';
      }
      if (byForm) r.nota = 'Documento = formulario';
      else if (cols.gema) r.nota = 'Documento = factura (In Bond)';
      else if (c2) r.nota = 'Modalidad ' + c2 + ': documento = factura';
      else if (courier) r.nota = 'Courier: documento = factura';
      else if (zf) r.nota = 'ZF: documento = factura';
      else if (pad) r.nota = 'Se agregó el 0 inicial de la DIM';
      var bad = /^nc\b/i.test(doc) ? 'Nota crédito (no incluida por defecto)'
        : !c2 && !courier && !zf && !cols.gema && !looksDecl(doc) ? 'Revisar: no parece número de declaración'
        : !fob ? 'Sin valor FOB' : '';
      if (bad) { r.incluir = false; r.nota = bad; }
      out.push(r);
    }
    return out;
  }

  // Número si son solo dígitos sin cero inicial (como el ejemplo de la plantilla); si no, texto para no perder ceros ni letras
  function cellOf(v) { var s = txt(v); return /^[1-9]\d{0,14}$/.test(s) ? { t: 'n', v: Number(s) } : { t: 's', v: s }; }

  // Akountik lee bien el FOB y los gastos de la DEX como texto con punto decimal ("1132.83").
  // Como número, o como texto con coma, los multiplica por 100 (113.283). Probado por Geral el 30/12/2026.
  function dec(v) { return { t: 's', v: v.toFixed(2) }; }

  function toTemplateRows(rows, kind) {
    return rows.filter(function (r) { return r.incluir; }).map(function (r) {
      return kind === 'impo'
        ? [cellOf(r.documento), cellOf(r.referencia), { t: 'n', v: r.fob }]
        : [{ t: 's', v: r.documento }, r.fecha == null ? null : { t: 'n', v: r.fecha }, cellOf(r.referencia), r.fob == null ? null : dec(r.fob),
           r.gastos == null ? null : dec(r.gastos)];
    });
  }

  // Mes (y año) que nombra un texto, p. ej. "Octubre 2026" -> {mes: 'octubre', anio: '2026'}
  function periodo(t) {
    var m = (' ' + norm(t) + ' ').match(new RegExp(' (' + MESES.join('|') + ') (?:de )?(\\d{4})? '));
    return m ? { mes: m[1], anio: m[2] || '' } : null;
  }

  /* Elige entre las hojas candidatas [{name, rows, aoa}] de un tipo. Nunca elige una hoja cuyo título es de otro año
     (plantillas viejas). Puntos: del mes del archivo (por nombre o título) +4, con filas +2, nombre sin mes +1,
     no es copia "(2)" +0,5; un título de otro mes resta 4 salvo en la hoja sin mes. Devuelve '' si ninguna sirve. */
  function pickSheet(cands, kind, fileName) {
    var p = periodo(fileName);
    var score = function (c) {
      var n = norm(c.name), exact = /^[a-z]+$/.test(n), s = (c.rows.length ? 2 : 0) + (exact ? 1 : 0) + (/\(\s*\d+\s*\)\s*$/.test(c.name) ? 0 : 0.5);
      var t = periodo((c.aoa || []).slice(0, 7).map(function (r) { return (r || []).join(' '); }).join(' '));
      if (p && p.anio && t && t.anio && t.anio !== p.anio) return null;
      var deMes = p && ((' ' + n + ' ').indexOf(' ' + p.mes + ' ') >= 0 || (t && t.mes === p.mes));
      if (deMes) s += 4; else if (p && t && !exact) s -= 4;
      return s;
    };
    var best = null, bs;
    cands.forEach(function (c) { var s = score(c); if (s != null && (!best || s > bs)) { best = c; bs = s; } });
    return best ? best.name : '';
  }

  var api = { detectKind: detectKind, sheetKind: sheetKind, visibleSheets: visibleSheets, parseSheet: parseSheet, toTemplateRows: toTemplateRows, pickSheet: pickSheet };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Conciliacion = api;
})(this);
