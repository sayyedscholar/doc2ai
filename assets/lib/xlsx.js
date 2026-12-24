/* doc2ai — XLSX / XLSM / XLSB-sheet converter */
(function (g) {
  'use strict';
  var D2A = (g.D2A = g.D2A || {});
  var U = D2A.util;
  var X = D2A.xml;

  function entryText(zip, name) {
    var e = D2A.zip.findEntry(zip, name);
    return e ? e.text() : Promise.resolve(null);
  }

  function colToIndex(ref) {
    var letters = String(ref).replace(/[^A-Z]/gi, '').toUpperCase();
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n - 1;
  }

  var BUILTIN_DATE_FORMATS = {
    14: 'date', 15: 'date', 16: 'date', 17: 'date', 18: 'time', 19: 'time',
    20: 'time', 21: 'time', 22: 'datetime', 27: 'date', 30: 'date',
    36: 'date', 45: 'time', 46: 'time', 47: 'datetime', 50: 'date',
    57: 'date', 58: 'date', 71: 'date', 72: 'date', 73: 'date',
    74: 'date', 75: 'date', 76: 'date', 77: 'date', 78: 'date',
    79: 'date', 80: 'date', 81: 'date', 82: 'date'
  };

  /* Number-format ids Excel writes without a <numFmt> entry. Keeping the
     codes lets us render percentages, grouped thousands and padded ids the
     way a person sees them in the sheet, instead of dumping raw floats. */
  var BUILTIN_FORMAT_CODES = {
    0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00',
    9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
    14: 'mm-dd-yy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy',
    18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss',
    22: 'm/d/yy h:mm', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)',
    39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
    45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@'
  };

  function splitFormatSections(code) {
    var out = [];
    var cur = '';
    var quoted = false;
    for (var i = 0; i < code.length; i++) {
      var ch = code.charAt(i);
      if (ch === '\\' && i + 1 < code.length) { cur += ch + code.charAt(++i); continue; }
      if (ch === '"') quoted = !quoted;
      if (ch === ';' && !quoted) { out.push(cur); cur = ''; continue; }
      cur += ch;
    }
    out.push(cur);
    return out;
  }

  /* Remove quoted literals, escapes, colour/locale blocks and padding
     instructions so the remaining text is only the numeric skeleton. */
  function cleanFormat(code) {
    return String(code)
      .replace(/"[^"]*"/g, '')
      .replace(/\\./g, '')
      .replace(/\[[^\]]*\]/g, '')
      .replace(/_.?/g, '')
      .replace(/\*.?/g, '');
  }

  function formatKind(code) {
    var cleaned = cleanFormat(code);
    if (!cleaned) return null;
    var s = cleaned.replace(/AM\/PM|A\/P/gi, '');
    var hasYear = /y/i.test(s);
    var hasDay = /d/i.test(s);
    var hasHour = /h/i.test(s);
    var hasSecond = /s/i.test(s);
    var hasMonth = /m/i.test(s);
    var hasColon = s.indexOf(':') >= 0;
    // "m" is both month and minute; a colon means it is a clock format.
    var date = hasYear || hasDay || (hasMonth && !hasColon);
    var time = hasHour || hasSecond || (hasMonth && hasColon);
    if (date && time) return 'datetime';
    if (date) return 'date';
    if (time) return 'time';
    return null;
  }

  function parseNumberFormat(code) {
    var section = splitFormatSections(code || '')[0] || '';
    var cleaned = cleanFormat(section);
    var upper = cleaned.toUpperCase();
    if (!cleaned || upper === 'GENERAL' || cleaned === '@') {
      return { empty: true, percent: false, decimals: 0, thousands: false, zeroPad: false, scientific: false };
    }
    var dot = cleaned.indexOf('.');
    var intPart = dot >= 0 ? cleaned.slice(0, dot) : cleaned;
    var decMatch = dot >= 0 ? /^[0#?]+/.exec(cleaned.slice(dot + 1)) : null;
    return {
      empty: false,
      percent: cleaned.indexOf('%') >= 0,
      decimals: decMatch ? decMatch[0].length : 0,
      thousands: intPart.indexOf(',') >= 0,
      zeroPad: /^0{2,}$/.test(intPart),
      scientific: /E[+-]0+/i.test(cleaned)
    };
  }

  function buildStyles(xmlText) {
    var formats = {};
    if (!xmlText) return { numFmts: formats, xf: [] };
    var root = X.parse(xmlText);
    if (!root) return { numFmts: formats, xf: [] };
    X.findAll(root, 'numFmt').forEach(function (nf) {
      var id = X.attr(nf, 'numFmtId');
      var code = X.attr(nf, 'formatCode') || '';
      if (id != null) formats[id] = code;
    });
    var xf = [];
    var cellXfs = X.child(root, 'cellXfs');
    if (cellXfs) {
      X.children(cellXfs, 'xf').forEach(function (x) {
        var id = X.attr(x, 'numFmtId');
        var code = formats[id];
        if (code === undefined && BUILTIN_FORMAT_CODES[id] !== undefined) code = BUILTIN_FORMAT_CODES[id];
        code = code || '';
        var kind = BUILTIN_DATE_FORMATS[id] || formatKind(code) || null;
        xf.push({ numFmtId: id, kind: kind, code: code, num: parseNumberFormat(code) });
      });
    }
    return { numFmts: formats, xf: xf };
  }

  function serialToDate(serial, kind, date1904) {
    if (!isFinite(serial)) return null;
    var base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
    var ms = Math.round(serial * 86400000);
    var d = new Date(base + ms);
    if (isNaN(d.getTime())) return null;
    var y = d.getUTCFullYear();
    var mo = d.getUTCMonth() + 1;
    var da = d.getUTCDate();
    var h = d.getUTCHours();
    var mi = d.getUTCMinutes();
    var se = d.getUTCSeconds();
    var p = function (n) { return n < 10 ? '0' + n : '' + n; };
    var datePart = y + '-' + p(mo) + '-' + p(da);
    var timePart = p(h) + ':' + p(mi) + (se ? ':' + p(se) : '');
    if (kind === 'time') return timePart;
    if (kind === 'datetime') return datePart + ' ' + timePart;
    return datePart;
  }

  function cleanNumber(num) {
    if (!isFinite(num)) return String(num);
    if (Math.abs(num) >= 1e15) return String(Math.round(num));
    var rounded = Number(num.toPrecision(15));
    if (Object.is(rounded, -0)) return '0';
    return String(rounded);
  }

  function groupThousands(s) {
    return s.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  }

  function fixedNumber(num, decimals, thousands) {
    if (!isFinite(num)) return String(num);
    var neg = num < 0 && Math.abs(num) >= Math.pow(10, -decimals) / 2;
    var parts = Math.abs(num).toFixed(decimals).split('.');
    if (thousands) parts[0] = groupThousands(parts[0]);
    return (neg ? '-' : '') + parts.join('.');
  }

  function formatNumber(num, style) {
    if (!style || !style.num || style.num.empty) return cleanNumber(num);
    var f = style.num;
    if (f.percent) return fixedNumber(num * 100, f.decimals, f.thousands) + '%';
    if (f.scientific) {
      return num.toExponential(Math.max(0, f.decimals)).toUpperCase().replace(/E([+-])(\d)$/, 'E$10$2');
    }
    if (f.zeroPad) {
      var width = 0;
      (String(style.code).match(/0+/g) || []).forEach(function (run) { width = Math.max(width, run.length); });
      var neg = num < 0;
      var digits = String(Math.round(Math.abs(num)));
      while (digits.length < width) digits = '0' + digits;
      return (neg ? '-' : '') + digits;
    }
    if (f.decimals > 0 || f.thousands) return fixedNumber(num, f.decimals, f.thousands);
    return String(Math.round(num));
  }

  function sharedString(si) {
    // Rich text: concatenate every <t>, skipping phonetic runs (rPh).
    var out = '';
    X.children(si).forEach(function (c) {
      if (c.local === 't') out += X.textOf(c);
      else if (c.local === 'r') {
        X.children(c, 't').forEach(function (t) { out += X.textOf(t); });
      }
    });
    return out;
  }

  function parseRange(ref) {
    var m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(String(ref || '').trim());
    if (!m) return null;
    var c1 = colToIndex(m[1]);
    var r1 = parseInt(m[2], 10) - 1;
    var c2 = m[3] ? colToIndex(m[3]) : c1;
    var r2 = m[4] ? parseInt(m[4], 10) - 1 : r1;
    return {
      r1: Math.min(r1, r2), c1: Math.min(c1, c2),
      r2: Math.max(r1, r2), c2: Math.max(c1, c2)
    };
  }

  /* A merged cell only stores its value in the top-left corner. Markdown
     tables have no span concept, so copy the value across the merge. This is
     what turns Excel's group headers into readable column names. */
  function applyMerges(rows, merges, limits) {
    merges.forEach(function (m) {
      if (!m || m.r1 >= limits.maxRows || m.c1 >= limits.maxCols) return;
      var r2 = Math.min(m.r2, limits.maxRows - 1);
      var c2 = Math.min(m.c2, limits.maxCols - 1);
      if ((r2 - m.r1 + 1) * (c2 - m.c1 + 1) > 5000) return;
      while (rows.length <= m.r1) rows.push([]);
      var src = rows[m.r1] && rows[m.r1][m.c1];
      if (src === undefined || src === null || String(src).trim() === '') return;
      for (var r = m.r1; r <= r2; r++) {
        while (rows.length <= r) rows.push([]);
        var row = rows[r];
        for (var c = m.c1; c <= c2; c++) {
          while (row.length < c) row.push('');
          if (row[c] === undefined || row[c] === null || String(row[c]).trim() === '') row[c] = src;
        }
      }
    });
  }

  function readSheet(xmlText, shared, styles, date1904, limits) {
    var empty = { rows: [], truncated: false, maxRow: 0, maxCol: 0, merges: [], formulaCells: 0 };
    var root = X.parse(xmlText);
    if (!root) return empty;
    var sheetData = X.child(root, 'sheetData');
    if (!sheetData) return empty;

    var rows = [];
    var truncated = false;
    var rowCount = 0;
    var formulaCells = 0;

    var rowNodes = X.children(sheetData, 'row');
    for (var r = 0; r < rowNodes.length; r++) {
      var rowNode = rowNodes[r];
      if (rowCount >= limits.maxRows) { truncated = true; break; }

      // Keep the row's real position so merge ranges line up. Sparse XML
      // omits empty rows entirely.
      var rowNum = parseInt(X.attr(rowNode, 'r') || '', 10);
      if (isFinite(rowNum) && rowNum > 0) {
        if (rowNum > limits.maxRows) { truncated = true; break; }
        while (rows.length < rowNum - 1) rows.push([]);
      }

      var cells = [];
      var cellNodes = X.children(rowNode, 'c');
      for (var c = 0; c < cellNodes.length; c++) {
        var cell = cellNodes[c];
        var ref = X.attr(cell, 'r');
        var idx = ref ? colToIndex(ref) : cells.length;
        if (idx >= limits.maxCols) { truncated = true; continue; }
        var type = X.attr(cell, 't') || 'n';
        var styleIdx = parseInt(X.attr(cell, 's') || '0', 10);
        var vNode = X.child(cell, 'v');
        var fNode = X.child(cell, 'f');
        var raw = vNode ? X.textOf(vNode) : '';
        var value = '';

        if (type === 's') {
          var si = shared[parseInt(raw, 10)];
          value = si === undefined ? '' : si;
        } else if (type === 'inlineStr') {
          var isNode = X.child(cell, 'is');
          value = isNode ? sharedString(isNode) : '';
        } else if (type === 'str') {
          value = raw;
        } else if (type === 'b') {
          value = raw === '1' ? 'TRUE' : 'FALSE';
        } else if (type === 'e') {
          value = raw || '#ERROR';
        } else {
          if (raw === '') {
            value = '';
          } else {
            var num = parseFloat(raw);
            if (!isFinite(num)) {
              value = raw;
            } else {
              var style = styles.xf[styleIdx];
              var kind = style ? style.kind : null;
              if (kind) {
                var d = serialToDate(num, kind, date1904);
                value = d === null ? raw : d;
              } else {
                value = formatNumber(num, style);
              }
            }
          }
        }

        if (fNode && !value) {
          value = '=' + (X.textOf(fNode) || '').trim();
          formulaCells++;
        }
        while (cells.length < idx) cells.push('');
        cells[idx] = value;
      }
      rows.push(cells);
      rowCount++;
    }

    var merges = [];
    var mergeNode = X.child(root, 'mergeCells');
    if (mergeNode) {
      X.children(mergeNode, 'mergeCell').forEach(function (m) {
        var range = parseRange(X.attr(m, 'ref'));
        if (range) merges.push(range);
      });
    }
    applyMerges(rows, merges, limits);

    // Trim trailing empty cells and rows.
    rows.forEach(function (row) {
      while (row.length && String(row[row.length - 1]).trim() === '') row.pop();
    });
    while (rows.length && rows[rows.length - 1].join('').trim() === '') rows.pop();

    var maxCol = 0;
    rows.forEach(function (row) { maxCol = Math.max(maxCol, row.length); });
    return { rows: rows, truncated: truncated, maxRow: rows.length, maxCol: maxCol, merges: merges, formulaCells: formulaCells };
  }

  function cellText(v) {
    return String(v == null ? '' : v).trim();
  }

  function nonEmptyCount(row) {
    var n = 0;
    (row || []).forEach(function (v) { if (cellText(v)) n++; });
    return n;
  }

  function isHeaderLike(row) {
    var n = 0;
    var nums = 0;
    (row || []).forEach(function (v) {
      var s = cellText(v);
      if (!s) return;
      n++;
      if (/^[-+]?(?:\d+\.?\d*|\.\d+)$/.test(s)) nums++;
    });
    return n >= 2 && nums / n <= 0.34;
  }

  function hasHorizontalMerge(merges, rowIndex) {
    return (merges || []).some(function (m) { return m.r1 === rowIndex && m.c2 > m.c1; });
  }

  /* A row that still shows raw formulas (no cached result) is data, not a
     second header line. Without this guard a merged header such as GLASS over
     two columns makes the first data row look like sub-headers. */
  function hasFormulaCell(row) {
    return (row || []).some(function (v) {
      var s = cellText(v);
      return s.length > 1 && s.charAt(0) === '=';
    });
  }

  function isTitleRow(row, width) {
    var vals = [];
    (row || []).forEach(function (v) { var s = cellText(v); if (s) vals.push(s); });
    if (vals.length < 4 || width <= 1) return false;
    var uniq = {};
    vals.forEach(function (v) { uniq[v] = 1; });
    return Object.keys(uniq).length === 1;
  }

  function findHeaderAhead(rows, from, maxCol) {
    var limit = Math.min(rows.length, from + 12);
    for (var i = from; i < limit; i++) {
      if (nonEmptyCount(rows[i]) >= 4 && isHeaderLike(rows[i]) && !hasFormulaCell(rows[i])) return i;
    }
    return -1;
  }

  /* Turn raw sheet rows into one clean table: drop banner/title rows above
     the real header, then merge a group-header row with the sub-header row
     underneath it (e.g. "TOLL FEE" over "ETV # | POINTS | AMOUNT"). */
  function prepareRows(rows, merges, maxCol) {
    var out = rows.slice();
    var offset = 0;
    var guard = 0;

    while (out.length && nonEmptyCount(out[0]) === 0) {
      out.shift();
      offset++;
    }

    while (out.length >= 2 && guard++ < 12) {
      var a = out[0];
      var an = nonEmptyCount(a);
      var title = isTitleRow(a, maxCol);
      var candidate = findHeaderAhead(out, 1, maxCol);
      var sparseTitle = an <= 4 && maxCol > 4 && candidate >= 0 &&
        nonEmptyCount(out[candidate]) >= Math.max(4, an + 2);
      if (!title && !sparseTitle) break;
      out.shift();
      offset++;
    }

    guard = 0;
    var combined = 0;
    while (out.length >= 2 && guard++ < 4) {
      var top = out[0];
      var sub = out[1];
      if (!hasHorizontalMerge(merges, offset)) break;
      // A second/third header line is only trusted when it also has a merge
      // of its own; otherwise it is ordinary data that happens to be textual.
      if (combined > 0 && !hasHorizontalMerge(merges, offset + combined + 1)) break;
      if (nonEmptyCount(top) < 2 || nonEmptyCount(sub) < 2 || !isHeaderLike(sub)) break;
      if (hasFormulaCell(sub)) break;
      var width = Math.max(top.length, sub.length);
      var head = [];
      for (var c = 0; c < width; c++) {
        var group = cellText(top[c]);
        var name = cellText(sub[c]);
        head.push(group && name && group !== name ? group + ' / ' + name : (group || name));
      }
      out[0] = head;
      out.splice(1, 1);
      combined++;
    }

    return out;
  }

  async function convert(bytes, opts) {
    opts = opts || {};
    var zip = await D2A.zip.readZip(bytes);

    var wbXml = await entryText(zip, 'xl/workbook.xml');
    if (!wbXml) throw new Error('This file is not a valid .xlsx (xl/workbook.xml is missing).');
    var wbRoot = X.parse(wbXml);
    if (!wbRoot) throw new Error('Could not parse the XLSX workbook.');

    var date1904 = false;
    var wbPr = X.child(wbRoot, 'workbookPr');
    if (wbPr && /^(1|true)$/i.test(X.attr(wbPr, 'date1904') || '')) date1904 = true;

    var relsXml = await entryText(zip, 'xl/_rels/workbook.xml.rels');
    var rels = {};
    if (relsXml) {
      var relRoot = X.parse(relsXml);
      X.findAll(relRoot, 'Relationship').forEach(function (rel) {
        var id = X.attr(rel, 'Id');
        var target = X.attr(rel, 'Target') || '';
        if (target.charAt(0) !== '/') target = 'xl/' + target.replace(/^\.\//, '');
        else target = target.slice(1);
        rels[id] = target;
      });
    }

    var sheetsXml = X.child(wbRoot, 'sheets');
    var sheetDefs = [];
    if (sheetsXml) {
      X.children(sheetsXml, 'sheet').forEach(function (sh) {
        sheetDefs.push({
          name: X.attr(sh, 'name') || 'Sheet',
          rid: X.attr(sh, 'id') || '',
          sheetId: X.attr(sh, 'sheetId') || ''
        });
      });
    }

    var shared = [];
    var ssXml = await entryText(zip, 'xl/sharedStrings.xml');
    if (ssXml) {
      var ssRoot = X.parse(ssXml);
      if (ssRoot) X.children(ssRoot, 'si').forEach(function (si) { shared.push(sharedString(si)); });
    }

    var styles = buildStyles(await entryText(zip, 'xl/styles.xml'));
    function sheetLimit(v) {
      if (v === undefined || v === null || v === '') return 0;
      var n = Number(v);
      if (!isFinite(n) || n <= 0) return 0;
      return Math.floor(n);
    }
    var rowCap = sheetLimit(opts.maxRows);
    var colCap = sheetLimit(opts.maxCols);
    /* 0 means no cap. Callers can still pass explicit positive limits. */
    var limits = {
      maxRows: rowCap > 0 ? rowCap : Infinity,
      maxCols: colCap > 0 ? colCap : Infinity,
      rowCap: rowCap,
      colCap: colCap
    };

    var sections = [];
    var meta = { sheets: [], rows: 0, truncated: false };
    var warnings = [];

    for (var i = 0; i < sheetDefs.length; i++) {
      var def = sheetDefs[i];
      var path = rels[def.rid] || 'xl/worksheets/sheet' + (i + 1) + '.xml';
      var sheetXml = await entryText(zip, path);
      var sheetName = def.name || 'Sheet ' + (i + 1);
      if (!sheetXml) {
        sections.push('## Sheet: ' + sheetName + '\n\n_(sheet data unavailable)_');
        meta.sheets.push({ name: sheetName, rows: 0 });
        continue;
      }

      var data = readSheet(sheetXml, shared, styles, date1904, limits);
      var rows = prepareRows(data.rows, data.merges, data.maxCol);
      var maxCol = 0;
      rows.forEach(function (row) { maxCol = Math.max(maxCol, row.length); });

      meta.rows += rows.length;
      if (data.truncated) meta.truncated = true;
      if (data.merges.length) meta.mergedCells = (meta.mergedCells || 0) + data.merges.length;
      if (data.formulaCells) meta.formulaCells = (meta.formulaCells || 0) + data.formulaCells;
      meta.sheets.push({ name: sheetName, rows: rows.length, columns: maxCol });

      var block = '## Sheet: ' + sheetName;
      if (!rows.length) {
        block += '\n\n_(empty sheet)_';
      } else {
        block += '\n\n' + U.mdTable(rows);
        if (data.truncated) {
          block += '\n\n> _Truncated: only the first ' +
            (limits.rowCap > 0 ? limits.rowCap + ' rows' : 'all rows') + ' / ' +
            (limits.colCap > 0 ? limits.colCap + ' columns' : 'all columns') + ' were included._';
        }
      }
      sections.push(block);
    }

    if (meta.truncated) warnings.push('Large spreadsheet: some rows/columns were truncated to keep the output AI-friendly.');
    if (meta.formulaCells) warnings.push(meta.formulaCells + ' cell' + (meta.formulaCells === 1 ? '' : 's') + ' contained formulas with no saved result; the formula text is shown instead of a value. Recalculate and save the workbook in Excel for computed numbers.');
    if (!sheetDefs.length) warnings.push('No worksheets were found in this workbook.');

    var title = '';
    var coreXml = await entryText(zip, 'docProps/core.xml');
    if (coreXml) {
      var cRoot = X.parse(coreXml);
      if (cRoot) {
        var t = X.child(cRoot, 'title');
        if (t && X.textOf(t).trim()) title = X.textOf(t).trim();
        var creator = X.child(cRoot, 'creator');
        if (creator && X.textOf(creator).trim()) meta.author = X.textOf(creator).trim();
      }
    }

    return {
      kind: 'xlsx',
      title: title,
      markdown: U.collapseBlankLines(sections.join('\n\n')),
      meta: meta,
      warnings: warnings
    };
  }

  D2A.converters = D2A.converters || {};
  D2A.converters.xlsx = convert;
})(typeof globalThis !== 'undefined' ? globalThis : this);
