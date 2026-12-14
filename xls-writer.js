/* Rellena una plantilla .xls (BIFF8) conservando todo su formato interno.
   Solo se reemplazan las filas de datos (fila 2 en adelante) de la única hoja;
   encabezados, estilos, anchos, propiedades y contenedor OLE se mantienen. */
(function (root) {
  'use strict';
  var END = 0xFFFFFFFE, FREE = 0xFFFFFFFF, FATSECT = 0xFFFFFFFD;
  var T = { BOF: 0x809, EOF: 0x0A, BOUNDSHEET: 0x85, SST: 0xFC, CONTINUE: 0x3C, EXTSST: 0xFF, INDEX: 0x20B,
    DIMENSIONS: 0x200, ROW: 0x208, DBCELL: 0xD7, NUMBER: 0x203, LABELSST: 0xFD, LABEL: 0x204, RK: 0x27E,
    MULRK: 0xBD, BLANK: 0x201, MULBLANK: 0xBE, FORMULA: 0x06, BOOLERR: 0x205, COLINFO: 0x7D };
  var CELL = [T.NUMBER, T.LABELSST, T.LABEL, T.RK, T.MULRK, T.BLANK, T.MULBLANK, T.FORMULA, T.BOOLERR];

  /* ---------- Contenedor OLE (CFB) ---------- */
  function cfbOpen(file) {
    var dv = new DataView(file.buffer, file.byteOffset, file.byteLength);
    var ss = 1 << dv.getUint16(0x1E, true);
    if (dv.getUint32(0x48, true) !== 0) throw new Error('Plantilla OLE no soportada (DIFAT extendido).');
    var csectFat = dv.getUint32(0x2C, true), fatSecs = [], fat = [];
    for (var i = 0; i < csectFat; i++) fatSecs.push(dv.getUint32(0x4C + 4 * i, true));
    var off = function (s) { return (s + 1) * ss; };
    fatSecs.forEach(function (s) { for (var j = 0; j < ss / 4; j++) fat.push(dv.getUint32(off(s) + 4 * j, true)); });
    var chain = function (s) { var c = []; while (s !== END) { c.push(s); s = fat[s]; } return c; };
    var dirSecs = chain(dv.getUint32(0x30, true)), entries = [];
    dirSecs.forEach(function (s) {
      for (var e = 0; e < ss / 128; e++) {
        var p = off(s) + e * 128, nl = dv.getUint16(p + 0x40, true), name = '';
        for (var k = 0; k + 2 < nl; k += 2) name += String.fromCharCode(dv.getUint16(p + k, true));
        entries.push({ name: name, pos: p, start: dv.getUint32(p + 0x74, true), size: dv.getUint32(p + 0x78, true) });
      }
    });
    return { file: file, dv: dv, ss: ss, fatSecs: fatSecs, fat: fat, chain: chain, off: off, entries: entries,
      cutoff: dv.getUint32(0x38, true) };
  }

  function cfbRead(file, name) {
    var c = cfbOpen(file), e = c.entries.find(function (x) { return x.name === name; });
    if (!e) throw new Error('No se encontró el stream ' + name + ' en la plantilla.');
    if (e.size < c.cutoff) throw new Error('Stream ' + name + ' demasiado pequeño (mini stream no soportado).');
    var out = new Uint8Array(e.size), p = 0;
    c.chain(e.start).forEach(function (s) { var n = Math.min(c.ss, e.size - p); out.set(file.subarray(c.off(s), c.off(s) + n), p); p += n; });
    return out;
  }

  // Reemplaza un stream: sus sectores viejos se liberan (y se ponen en cero) y el nuevo contenido va al final del archivo.
  function cfbReplace(file, name, data) {
    var c = cfbOpen(file), ss = c.ss, per = ss / 4, fat = c.fat.slice();
    var e = c.entries.find(function (x) { return x.name === name; });
    if (!e || data.length < c.cutoff) throw new Error('No se puede reemplazar ' + name + '.');
    var old = c.chain(e.start);
    var nsec = Math.ceil((file.length - ss) / ss), need = Math.ceil(data.length / ss), extraFat = 0;
    while ((c.fatSecs.length + extraFat) * per < nsec + need + extraFat) extraFat++;
    if (c.fatSecs.length + extraFat > 109) throw new Error('Archivo demasiado grande.');
    var out = new Uint8Array(ss + (nsec + need + extraFat) * ss);
    out.set(file.subarray(0, Math.min(file.length, out.length)));
    old.forEach(function (s) { fat[s] = FREE; out.fill(0, c.off(s), c.off(s) + ss); });
    while (fat.length < (c.fatSecs.length + extraFat) * per) fat.push(FREE);
    for (var i = 0; i < need; i++) fat[nsec + i] = i === need - 1 ? END : nsec + i + 1;
    out.set(data, c.off(nsec));
    var fatSecs = c.fatSecs.slice();
    for (i = 0; i < extraFat; i++) { fatSecs.push(nsec + need + i); fat[nsec + need + i] = FATSECT; }
    var dv = new DataView(out.buffer);
    fatSecs.forEach(function (s, k) { for (var j = 0; j < per; j++) dv.setUint32(c.off(s) + 4 * j, fat[k * per + j], true); });
    dv.setUint32(0x2C, fatSecs.length, true);
    fatSecs.forEach(function (s, k) { dv.setUint32(0x4C + 4 * k, s, true); });
    dv.setUint32(e.pos + 0x74, nsec, true);
    dv.setUint32(e.pos + 0x78, data.length, true);
    return out;
  }

  /* ---------- Registros BIFF ---------- */
  function parseRecords(s) {
    var dv = new DataView(s.buffer, s.byteOffset, s.byteLength), r = [], p = 0;
    while (p + 4 <= s.length) {
      var t = dv.getUint16(p, true), l = dv.getUint16(p + 2, true);
      r.push({ t: t, off: p, body: s.slice(p + 4, p + 4 + l) });
      p += 4 + l;
    }
    return r;
  }
  function rec(t, body) { var b = new Uint8Array(4 + body.length); var d = new DataView(b.buffer); d.setUint16(0, t, true); d.setUint16(2, body.length, true); b.set(body, 4); return b; }
  function u16(b, p) { return b[p] | (b[p + 1] << 8); }
  function u32(b, p) { return (b[p] | (b[p + 1] << 8) | (b[p + 2] << 16)) + b[p + 3] * 16777216; }
  function body(n, fill) { var b = new Uint8Array(n); var d = new DataView(b.buffer); fill(d); return b; }

  // Entradas crudas de la SST (para conservar las cadenas existentes tal cual)
  function sstEntries(recs, i) {
    var parts = [recs[i].body.subarray(8)], j = i + 1;
    while (recs[j] && recs[j].t === T.CONTINUE) parts.push(recs[j++].body);
    var n = u32(recs[i].body, 4), out = [], pi = 0, p = 0;
    var take = function (k) { var b = parts[pi].subarray(p, p + k); p += k; return b; };
    var next = function () { if (p >= parts[pi].length) { pi++; p = 0; } };
    for (var s = 0; s < n; s++) {
      next();
      var h = take(3), cch = u16(h, 0), flags = h[2], extra = [], bytes = [h];
      if (flags & 8) { var cr = take(2); bytes.push(cr); extra.push(4 * u16(cr, 0)); }
      if (flags & 4) { var ex = take(4); bytes.push(ex); extra.push(u32(ex, 0)); }
      var left = cch, wide = flags & 1;
      while (left > 0) {
        if (p >= parts[pi].length) { pi++; wide = parts[pi][0] & 1; p = 1; } // CONTINUE a mitad de texto: trae su propio grbit
        var fit = Math.min(left, Math.floor((parts[pi].length - p) / (wide ? 2 : 1)));
        if (wide !== (flags & 1)) throw new Error('SST de plantilla no soportada.');
        bytes.push(take(fit * (wide ? 2 : 1))); left -= fit;
      }
      var ext = extra.reduce(function (a, b) { return a + b; }, 0);
      while (ext > 0) { next(); var k = Math.min(ext, parts[pi].length - p); bytes.push(take(k)); ext -= k; }
      out.push(concat(bytes));
    }
    return { entries: out, end: j };
  }

  function encodeStr(s) {
    var wide = /[^\x00-\xff]/.test(s), b = new Uint8Array(3 + s.length * (wide ? 2 : 1));
    b[0] = s.length & 255; b[1] = s.length >> 8; b[2] = wide ? 1 : 0;
    for (var i = 0; i < s.length; i++) { var c = s.charCodeAt(i); if (wide) { b[3 + 2 * i] = c & 255; b[4 + 2 * i] = c >> 8; } else b[3 + i] = c; }
    return b;
  }

  function concat(arrs) {
    var n = arrs.reduce(function (a, b) { return a + b.length; }, 0), o = new Uint8Array(n), p = 0;
    arrs.forEach(function (a) { o.set(a, p); p += a.length; });
    return o;
  }

  // SST + CONTINUE + EXTSST empezando en la posición absoluta `base` del stream
  function buildSST(entries, total, base) {
    var MAX = 8224, out = [], cur = [body(8, function (d) { d.setUint32(0, total, true); d.setUint32(4, entries.length, true); })];
    var curLen = 8, recStart = base, dsst = Math.max(8, Math.ceil(entries.length / 128)), ext = [];
    var flush = function (type) { var r = rec(type, concat(cur)); out.push(r); recStart += r.length; cur = []; curLen = 0; };
    var type = T.SST;
    entries.forEach(function (e, k) {
      if (e.length > MAX) throw new Error('Texto demasiado largo para la plantilla.');
      if (curLen + e.length > MAX) { flush(type); type = T.CONTINUE; }
      if (k % dsst === 0) ext.push([recStart + 4 + curLen, 4 + curLen]);
      cur.push(e); curLen += e.length;
    });
    flush(type);
    out.push(rec(T.EXTSST, body(2 + 8 * ext.length, function (d) {
      d.setUint16(0, dsst, true);
      ext.forEach(function (x, i) { d.setUint32(2 + 8 * i, x[0], true); d.setUint16(6 + 8 * i, x[1], true); });
    })));
    return concat(out);
  }

  // XF de cada columna según la fila de ejemplo (fila 2) o, si falta, el COLINFO de la columna
  function exampleXfs(recs, from, to) {
    var xf = {};
    for (var i = from; i < to; i++) {
      var r = recs[i], b = r.body;
      if (CELL.indexOf(r.t) < 0 || u16(b, 0) !== 1) continue;
      if (r.t === T.MULRK || r.t === T.MULBLANK) {
        var first = u16(b, 2), step = r.t === T.MULRK ? 6 : 2, n = (b.length - 6) / step;
        for (var k = 0; k < n; k++) xf[first + k] = u16(b, 4 + k * step);
      } else xf[u16(b, 2)] = u16(b, 4);
    }
    recs.forEach(function (r) {
      if (r.t !== T.COLINFO) return;
      for (var c = u16(r.body, 0); c <= u16(r.body, 2); c++) if (!(c in xf)) xf[c] = u16(r.body, 6);
    });
    return xf;
  }

  /* rows: arreglo de filas; cada fila es un arreglo de celdas {t:'s'|'n', v} o null (vacía). */
  function fillTemplate(fileBytes, rows) {
    var file = new Uint8Array(fileBytes), wb = cfbRead(file, 'Workbook'), recs = parseRecords(wb);
    var bofs = recs.map(function (r, i) { return r.t === T.BOF ? i : -1; }).filter(function (i) { return i >= 0; });
    var sheets = recs.filter(function (r) { return r.t === T.BOUNDSHEET; });
    if (sheets.length !== 1 || bofs.length !== 2) throw new Error('La plantilla debe tener una sola hoja.');
    var sh = bofs[1];
    var find = function (t, a, b) { for (var i = a; i < b; i++) if (recs[i].t === t) return i; return -1; };
    var iSST = find(T.SST, 0, sh), iIndex = find(T.INDEX, sh, recs.length), iDim = find(T.DIMENSIONS, sh, recs.length);
    if (iSST < 0 || iIndex < 0 || iDim < 0) throw new Error('Estructura de plantilla no reconocida.');
    var iRow = find(T.ROW, iDim, recs.length), iEnd = iRow;
    for (var i = iRow; i < recs.length && (recs[i].t === T.ROW || recs[i].t === T.DBCELL || CELL.indexOf(recs[i].t) >= 0); i++) iEnd = i + 1;
    var xf = exampleXfs(recs, iRow, iEnd);

    // Encabezado (fila 1) intacto; plantilla de registro ROW para las filas nuevas
    var headCells = [], headRow = null, dataRow = null;
    for (i = iRow; i < iEnd; i++) {
      var r = recs[i];
      if (r.t === T.ROW) { if (u16(r.body, 0) === 0) headRow = r.body; else if (!dataRow) dataRow = r.body; }
      else if (CELL.indexOf(r.t) >= 0 && u16(r.body, 0) === 0) headCells.push(rec(r.t, r.body));
    }
    dataRow = dataRow || headRow;

    // SST: cadenas existentes + nuevas
    var sst = sstEntries(recs, iSST), entries = sst.entries.slice(), idx = {}, total = 0;
    recs.slice(iRow, iEnd).forEach(function (r) { if (r.t === T.LABELSST && u16(r.body, 0) === 0) total++; });
    var iExt = sst.end < recs.length && recs[sst.end].t === T.EXTSST ? sst.end + 1 : sst.end;

    var allRows = [{ rowRec: headRow, cells: headCells, rw: 0 }];
    rows.forEach(function (cells, n) {
      var rw = n + 1, out = [], first = -1, last = -1;
      cells.forEach(function (c, col) {
        if (c == null || c.v === '' || c.v == null) return;
        if (!(col in xf)) throw new Error('Columna ' + (col + 1) + ' sin formato en la plantilla.');
        if (c.t === 'n') {
          out.push(rec(T.NUMBER, body(14, function (d) { d.setUint16(0, rw, true); d.setUint16(2, col, true); d.setUint16(4, xf[col], true); d.setFloat64(6, c.v, true); })));
        } else {
          var s = String(c.v);
          if (!(s in idx)) { idx[s] = entries.length; entries.push(encodeStr(s)); }
          total++;
          out.push(rec(T.LABELSST, body(10, function (d) { d.setUint16(0, rw, true); d.setUint16(2, col, true); d.setUint16(4, xf[col], true); d.setUint32(6, idx[s], true); })));
        }
        if (first < 0) first = col; last = col;
      });
      if (!out.length) return;
      var rr = dataRow.slice(); var d = new DataView(rr.buffer);
      d.setUint16(0, rw, true); d.setUint16(2, first, true); d.setUint16(4, last + 1, true);
      allRows.push({ rowRec: rr, cells: out, rw: rw });
    });
    allRows.forEach(function (r, k) { // renumera filas tras omitir vacías
      r.rw = k; var d = new DataView(r.rowRec.buffer, r.rowRec.byteOffset); d.setUint16(0, k, true);
      if (k) r.cells.forEach(function (c) { c[4] = k & 255; c[5] = k >> 8; });
    });

    // Globales: todo igual salvo SST/EXTSST y la posición de la hoja en BOUNDSHEET
    var gparts = [], gp = 0, bsPos = -1;
    for (i = 0; i < sh; i++) {
      var g = i === iSST ? buildSST(entries, total, gp) : (i > iSST && i < iExt) ? null : rec(recs[i].t, recs[i].body);
      if (!g) continue;
      if (recs[i].t === T.BOUNDSHEET) bsPos = gp;
      gparts.push(g); gp += g.length;
    }
    var globals = concat(gparts), sheetPos = globals.length;
    new DataView(globals.buffer).setUint32(bsPos + 4, sheetPos, true);

    // Hoja: bloques de 32 filas (ROW..., celdas..., DBCELL) + INDEX y DIMENSIONS
    var nBlocks = Math.ceil(allRows.length / 32), indexLen = 4 + 16 + 4 * nBlocks;
    var map = {}, p = sheetPos, parts = [];
    var emit = function (bytes) { parts.push(bytes); p += bytes.length; };
    for (i = sh; i < iIndex; i++) { map[recs[i].off] = p; emit(rec(recs[i].t, recs[i].body)); }
    var indexPos = p; emit(new Uint8Array(indexLen));
    for (i = iIndex + 1; i < iDim; i++) { map[recs[i].off] = p; emit(rec(recs[i].t, recs[i].body)); }
    var maxCol = 0; allRows.forEach(function (r) { maxCol = Math.max(maxCol, u16(r.rowRec, 4)); });
    emit(rec(T.DIMENSIONS, body(14, function (d) { d.setUint32(4, allRows.length, true); d.setUint16(10, maxCol, true); })));
    for (i = iDim + 1; i < iRow; i++) { map[recs[i].off] = p; emit(rec(recs[i].t, recs[i].body)); }
    var dbcells = [];
    for (var b = 0; b < nBlocks; b++) {
      var blk = allRows.slice(b * 32, b * 32 + 32), rowStart = p, firsts = [];
      blk.forEach(function (r) { emit(rec(T.ROW, r.rowRec)); });
      blk.forEach(function (r) { firsts.push(p); r.cells.forEach(emit); });
      dbcells.push(p);
      emit(rec(T.DBCELL, body(4 + 2 * blk.length, function (d) {
        d.setUint32(0, p - rowStart, true);
        firsts.forEach(function (f, k) { d.setUint16(4 + 2 * k, k ? f - firsts[k - 1] : f - (rowStart + 20), true); });
      })));
    }
    for (i = iEnd; i < recs.length; i++) emit(rec(recs[i].t, recs[i].body));
    var sheet = concat(parts), oldIdx = recs[iIndex].body;
    var ib = new DataView(sheet.buffer, indexPos - sheetPos);
    ib.setUint16(0, T.INDEX, true); ib.setUint16(2, indexLen - 4, true);
    ib.setUint32(8, 0, true); ib.setUint32(12, allRows.length, true);
    ib.setUint32(16, map[u32(oldIdx, 12)] || 0, true);
    dbcells.forEach(function (x, k) { ib.setUint32(20 + 4 * k, x, true); });

    return cfbReplace(file, 'Workbook', concat([globals, sheet]));
  }

  var api = { fillTemplate: fillTemplate, cfbRead: cfbRead, parseRecords: parseRecords };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.XlsTemplate = api;
})(this);
