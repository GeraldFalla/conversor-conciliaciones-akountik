/* Lee las hojas de Importaciones / Exportaciones de la conciliación y arma las filas de las plantillas. */
(function (root) {
  'use strict';
  var HEAD = { impo: 'declaracion de importacion no', expo: 'declaracion de exportacion no' };
  // Otros nombres de la columna de la declaración; solo cuentan en la fila de encabezado (la que tiene "Factura No.")
  var ALT = { impo: ['declaracion de importacion', 'no aceptacion', 'declaracion'], expo: ['declaracion de exportacion', 'declaracion'] };
  var MOD = { impo: 'modalidad importacion', expo: 'modalidad exportacion' };
  var MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];

  function norm(v) { return String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }
  function txt(v) { return v == null ? '' : String(v).trim(); }
  function num(v) { return typeof v === 'number' && isFinite(v) ? v : null; }
  function round2(v) { return Math.round(v * 100) / 100; }

  // Columna de la declaración en una fila normalizada, o -1 si la fila no es encabezado de ese tipo
  function headCol(n, kind) {
    var d = n.indexOf(HEAD[kind]);
    if (d >= 0 || n.indexOf('factura no') < 0) return d;
    for (var i = 0; i < ALT[kind].length; i++) {
      var a = ALT[kind][i], j = n.indexOf(a);
      // "Declaración" o "No. Aceptación" a secas no dicen el tipo: lo confirma la columna de modalidad
      if (j >= 0 && (a.indexOf(kind === 'impo' ? 'importacion' : 'exportacion') >= 0 || n.indexOf(MOD[kind]) >= 0)) return j;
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
    return {
      cons: n.indexOf('cons'), fact: n.indexOf('factura no'), doc: d, fob: after('valor fob'),
      mod: n.indexOf(kind === 'impo' ? 'modalidad importacion' : 'modalidad exportacion'),
      code: n.indexOf('modalidad'), fecha: after('fecha declaracion exportacion'), form: after('formulario'),
      gastos: [after('fletes'), after('seguros'), after('otros gastos')]
    };
  }

  /* Devuelve [{cons, documento, referencia, fecha, fob, gastos, modalidad, incluir, nota, fila}] */
  function parseSheet(aoa, kind) {
    var cols = null, lastRef = '', out = [];
    aoa.forEach(function (row, i) {
      row = row || [];
      var n = row.map(norm), d = headCol(n, kind);
      if (d >= 0) { cols = mapCols(n, d, kind); lastRef = ''; return; }
      if (!cols) return;
      var cell = function (c) { return c >= 0 ? row[c] : null; };
      var fact = txt(cell(cols.fact)), doc = txt(cell(cols.doc));
      var split = doc.split('/').map(function (x) { return x.trim(); });
      if (split.length === 2) { // "declaración / factura" en la misma celda
        var k = /^\d{12,}$/.test(split[1]) && !/^\d{12,}$/.test(split[0]) ? 1 : 0;
        doc = split[k]; fact = fact || split[1 - k];
      }
      if (/^total/i.test(fact) || /^total/i.test(doc)) { lastRef = ''; return; }
      if (fact) lastRef = fact;
      var ref = fact || lastRef; // filas de continuación (varias declaraciones para una factura)
      var mod = txt(cell(cols.mod)), code = txt(cell(cols.code));
      var courier = /cou?r+i?er/i.test(mod + ' ' + code);
      var c2 = kind === 'impo' && /^c2/i.test(code || mod);
      if (c2 || (courier && !doc)) doc = ref;
      var form = txt(cell(cols.form)), byForm = /\d{5}/.test(form); // zona franca: el número va en "Formulario"
      if (byForm) doc = form;
      if (!doc) return;
      var fob = num(cell(cols.fob)), r = {
        cons: txt(cell(cols.cons)), documento: doc, referencia: ref, fob: fob == null ? null : round2(fob),
        modalidad: [mod, code].filter(Boolean).join(' · '), incluir: true, nota: '', fila: i + 1
      };
      if (kind === 'expo') {
        var f = cell(cols.fecha);
        r.fecha = num(f);
        var g = cols.gastos.reduce(function (a, c) { return a + (num(cell(c)) || 0); }, 0);
        r.gastos = g ? round2(g) : null;
        if (r.fecha == null) r.nota = 'Sin fecha de declaración';
      }
      if (byForm) r.nota = 'Documento = formulario';
      else if (c2) r.nota = 'Modalidad ' + code + ': documento = factura';
      else if (courier) r.nota = 'Courier';
      var bad = /^nc\b/i.test(doc) ? 'Nota crédito (no incluida por defecto)'
        : !c2 && !courier && !/\d{5}/.test(doc) ? 'Revisar: no parece número de declaración'
        : !fob ? 'Sin valor FOB' : '';
      if (bad) { r.incluir = false; r.nota = bad; }
      out.push(r);
    });
    return out;
  }

  // Número si son solo dígitos sin cero inicial (como el ejemplo de la plantilla); si no, texto para no perder ceros ni letras
  function cellOf(v) { var s = txt(v); return /^[1-9]\d{0,14}$/.test(s) ? { t: 'n', v: Number(s) } : { t: 's', v: s }; }

  function toTemplateRows(rows, kind) {
    return rows.filter(function (r) { return r.incluir; }).map(function (r) {
      return kind === 'impo'
        ? [cellOf(r.documento), cellOf(r.referencia), { t: 'n', v: r.fob }]
        : [{ t: 's', v: r.documento }, r.fecha == null ? null : { t: 'n', v: r.fecha }, cellOf(r.referencia), { t: 'n', v: r.fob },
           r.gastos == null ? null : { t: 'n', v: r.gastos }];
    });
  }

  // Mes (y año) que nombra un texto, p. ej. "Octubre 2026" -> {mes: 'octubre', anio: '2026'}
  function periodo(t) {
    var m = (' ' + norm(t) + ' ').match(new RegExp(' (' + MESES.join('|') + ') (?:de )?(\\d{4})? '));
    return m ? { mes: m[1], anio: m[2] || '' } : null;
  }

  /* Elige entre las hojas candidatas [{name, rows, aoa}] de un tipo. Puntos: la hoja es del mes del archivo
     (por su nombre o por el título de las primeras filas) +4, tiene filas +2, se llama justo
     "Importaciones"/"Exportaciones" +1; un título de otro mes resta 4 salvo en la hoja con ese nombre exacto.
     Empate: la primera. */
  function pickSheet(cands, kind, fileName) {
    var p = periodo(fileName), base = kind === 'impo' ? 'importaciones' : 'exportaciones';
    var score = function (c) {
      var n = norm(c.name), exact = n === base, s = (c.rows.length ? 2 : 0) + (exact ? 1 : 0);
      var t = periodo((c.aoa || []).slice(0, 7).map(function (r) { return (r || []).join(' '); }).join(' '));
      var deMes = p && ((' ' + n + ' ').indexOf(' ' + p.mes + ' ') >= 0 || (t && t.mes === p.mes && (!t.anio || !p.anio || t.anio === p.anio)));
      if (deMes) s += 4; else if (p && t && !exact) s -= 4;
      return s;
    };
    var best = null, bs;
    cands.forEach(function (c) { var s = score(c); if (!best || s > bs) { best = c; bs = s; } });
    return best ? best.name : '';
  }

  // Solo hojas cuyo nombre empieza por Importaciones / Exportaciones (con o sin mes); se ignoran copias "(2)"
  function kindByName(name) {
    var n = norm(name);
    if (/\(\d+\)\s*$/.test(name)) return null;
    return /^impor/.test(n) ? 'impo' : /^expor/.test(n) ? 'expo' : null;
  }

  var api = { detectKind: detectKind, kindByName: kindByName, parseSheet: parseSheet, toTemplateRows: toTemplateRows, pickSheet: pickSheet };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Conciliacion = api;
})(this);
