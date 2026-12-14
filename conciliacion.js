/* Lee las hojas de Importaciones / Exportaciones de la conciliación y arma las filas de las plantillas. */
(function (root) {
  'use strict';
  var HEAD = { impo: 'declaracion de importacion no', expo: 'declaracion de exportacion no' };

  function norm(v) { return String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }
  function txt(v) { return v == null ? '' : String(v).trim(); }
  function num(v) { return typeof v === 'number' && isFinite(v) ? v : null; }
  function round2(v) { return Math.round(v * 100) / 100; }

  // Tipo de hoja según el encabezado de la declaración
  function detectKind(aoa) {
    for (var i = 0; i < aoa.length; i++) {
      var n = (aoa[i] || []).map(norm);
      if (n.indexOf(HEAD.impo) >= 0) return 'impo';
      if (n.indexOf(HEAD.expo) >= 0) return 'expo';
    }
    return null;
  }

  function mapCols(n, d, kind) {
    var after = function (name) { for (var i = d + 1; i < n.length; i++) if (n[i] === name) return i; return -1; };
    return {
      cons: n.indexOf('cons'), fact: n.indexOf('factura no'), doc: d, fob: after('valor fob'),
      mod: n.indexOf(kind === 'impo' ? 'modalidad importacion' : 'modalidad exportacion'),
      code: n.indexOf('modalidad'), fecha: after('fecha declaracion exportacion'),
      gastos: [after('fletes'), after('seguros'), after('otros gastos')]
    };
  }

  /* Devuelve [{cons, documento, referencia, fecha, fob, gastos, modalidad, incluir, nota, fila}] */
  function parseSheet(aoa, kind) {
    var cols = null, lastRef = '', out = [];
    aoa.forEach(function (row, i) {
      row = row || [];
      var n = row.map(norm), d = n.indexOf(HEAD[kind]);
      if (d >= 0) { cols = mapCols(n, d, kind); lastRef = ''; return; }
      if (!cols) return;
      var cell = function (c) { return c >= 0 ? row[c] : null; };
      var fact = txt(cell(cols.fact)), doc = txt(cell(cols.doc));
      if (/^total/i.test(fact) || /^total/i.test(doc)) { lastRef = ''; return; }
      if (fact) lastRef = fact;
      var ref = fact || lastRef; // filas de continuación (varias declaraciones para una factura)
      var mod = txt(cell(cols.mod)), code = txt(cell(cols.code));
      var courier = /cou?r+i?er/i.test(mod + ' ' + code);
      var c2 = kind === 'impo' && /^c2/i.test(code || mod);
      if (c2 || (courier && !doc)) doc = ref;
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
      if (c2) r.nota = 'Modalidad ' + code + ': documento = factura';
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

  var api = { detectKind: detectKind, parseSheet: parseSheet, toTemplateRows: toTemplateRows };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Conciliacion = api;
})(this);
