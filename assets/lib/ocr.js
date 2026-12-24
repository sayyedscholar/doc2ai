/* Image and scanned-PDF OCR. Tesseract.js is loaded lazily from a pinned CDN
   build the first time an image is converted, so text-only conversions stay
   dependency-free and offline. The image itself never leaves the tab: only
   the engine and the selected language data are downloaded. */
(function (global) {
  'use strict';

  var D2A = global.D2A = global.D2A || {};
  var VERSION = '7.0.0';
  var CDN = 'https://cdn.jsdelivr.net/npm/tesseract.js@' + VERSION + '/dist/tesseract.min.js';
  var LANGUAGE = 'eng';

  var LANGUAGES = [
    { code: 'eng', label: 'English' },
    { code: 'ara', label: 'Arabic' },
    { code: 'urd', label: 'Urdu' },
    { code: 'hin', label: 'Hindi' },
    { code: 'ben', label: 'Bengali' },
    { code: 'fas', label: 'Persian' },
    { code: 'chi_sim', label: 'Chinese (Simplified)' },
    { code: 'chi_tra', label: 'Chinese (Traditional)' },
    { code: 'jpn', label: 'Japanese' },
    { code: 'kor', label: 'Korean' },
    { code: 'rus', label: 'Russian' },
    { code: 'ukr', label: 'Ukrainian' },
    { code: 'ell', label: 'Greek' },
    { code: 'heb', label: 'Hebrew' },
    { code: 'tur', label: 'Turkish' },
    { code: 'spa', label: 'Spanish' },
    { code: 'fra', label: 'French' },
    { code: 'deu', label: 'German' },
    { code: 'por', label: 'Portuguese' },
    { code: 'ita', label: 'Italian' },
    { code: 'nld', label: 'Dutch' },
    { code: 'pol', label: 'Polish' },
    { code: 'ind', label: 'Indonesian' },
    { code: 'vie', label: 'Vietnamese' },
    { code: 'tha', label: 'Thai' },
    { code: 'swa', label: 'Swahili' }
  ];

  function languageName(code) {
    var codes = String(code || LANGUAGE).split('+');
    var labels = [];
    for (var i = 0; i < codes.length; i++) {
      for (var j = 0; j < LANGUAGES.length; j++) {
        if (LANGUAGES[j].code === codes[i]) { labels.push(LANGUAGES[j].label); break; }
      }
    }
    return labels.length ? labels.join(' + ') : String(code || LANGUAGE);
  }

  function normalizeLang(lang) {
    var code = String(lang || LANGUAGE).trim().toLowerCase();
    return /^[a-z0-9_]+(\+[a-z0-9_]+)*$/.test(code) ? code : LANGUAGE;
  }

  var MIME = {
    jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif',
    webp: 'image/webp', bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff',
    ico: 'image/x-icon', avif: 'image/avif', heic: 'image/heic', heif: 'image/heic',
    jp2: 'image/jp2', j2k: 'image/jp2', jpx: 'image/jp2'
  };

  var loaderPromise = null;
  var workerPromise = null;
  var worker = null;
  var workerLang = '';
  var idleTimer = null;
  var progressSink = null;

  /* ---------------- engine ---------------- */

  function loadEngine() {
    if (global.Tesseract && global.Tesseract.createWorker) return Promise.resolve(global.Tesseract);
    if (loaderPromise) return loaderPromise;
    loaderPromise = new Promise(function (resolve, reject) {
      if (typeof document === 'undefined') {
        reject(new Error('OCR needs a browser'));
        return;
      }
      var script = document.createElement('script');
      script.src = CDN;
      script.async = true;
      script.crossOrigin = 'anonymous';
      script.integrity = 'sha384-2BQ3U3OdKOb0Uczxqr41I9UvZkzr4V9Hv8uSzMMZAlmhsFClvdZX5wi5fDCzG+tM';
      script.onload = function () {
        if (global.Tesseract && global.Tesseract.createWorker) {
          resolve(global.Tesseract);
        } else {
          loaderPromise = null;
          reject(new Error('the OCR library did not initialise'));
        }
      };
      script.onerror = function () {
        loaderPromise = null;
        reject(new Error('the OCR engine could not be downloaded (offline or blocked)'));
      };
      document.head.appendChild(script);
    });
    return loaderPromise;
  }

  function friendlyStatus(status) {
    switch (status) {
      case 'loading tesseract core': return 'Loading OCR engine';
      case 'initializing tesseract': return 'Starting OCR engine';
      case 'loading language traineddata': return 'Loading language data';
      case 'initializing api': return 'Preparing OCR';
      case 'recognizing text': return 'Reading text';
      default:
        return status ? status.charAt(0).toUpperCase() + status.slice(1) : 'Working';
    }
  }

  function report(message) {
    if (!progressSink || !message) return;
    progressSink({
      status: friendlyStatus(message.status),
      progress: typeof message.progress === 'number' ? message.progress : 0
    });
  }

  function stopWorker() {
    if (idleTimer) {
      clearTimeout(idleTimer);
      idleTimer = null;
    }
    var old = worker;
    worker = null;
    workerPromise = null;
    workerLang = '';
    if (old) {
      try { old.terminate(); } catch (e) { /* ignore */ }
    }
  }

  function getWorker(lang) {
    lang = normalizeLang(lang);
    if (idleTimer) {
      clearTimeout(idleTimer);
      idleTimer = null;
    }
    if (worker && workerLang === lang) return Promise.resolve(worker);
    if (workerPromise && workerLang === lang) return workerPromise;
    if (worker || workerPromise) stopWorker();
    workerLang = lang;
    workerPromise = loadEngine().then(function (T) {
      return T.createWorker(lang, 1, { logger: report });
    }).then(function (created) {
      worker = created;
      return created;
    }).catch(function (err) {
      workerPromise = null;
      workerLang = '';
      throw err;
    });
    return workerPromise;
  }

  /* Reusing the worker keeps a batch of images fast. Stop it after a minute
     of inactivity so the WASM heap is not held forever. */
  function scheduleIdleStop() {
    if (idleTimer) clearTimeout(idleTimer);
    idleTimer = setTimeout(function () {
      stopWorker();
    }, 60000);
  }

  /* ---------------- image decoding ---------------- */

  function mimeFor(name) {
    var ext = String(name || '').split('.').pop().toLowerCase();
    return MIME[ext] || 'application/octet-stream';
  }

  async function decodeImage(bytes, name) {
    var blob = new Blob([bytes], { type: mimeFor(name) });
    if (typeof createImageBitmap === 'function') {
      try {
        return await createImageBitmap(blob, { imageOrientation: 'from-image' });
      } catch (e) {
        try { return await createImageBitmap(blob); } catch (e2) { /* fall through */ }
      }
    }
    return await new Promise(function (resolve, reject) {
      var url = URL.createObjectURL(blob);
      var img = new Image();
      img.onload = function () {
        URL.revokeObjectURL(url);
        resolve(img);
      };
      img.onerror = function () {
        URL.revokeObjectURL(url);
        reject(new Error('the browser could not decode this image format'));
      };
      img.src = url;
    });
  }

  /* ---------------- preprocessing ---------------- */

  function otsu(hist, total) {
    var sum = 0;
    var i;
    for (i = 0; i < 256; i++) sum += i * hist[i];
    var sumB = 0;
    var weightB = 0;
    var best = 127;
    var bestVariance = -1;
    for (i = 0; i < 256; i++) {
      weightB += hist[i];
      if (!weightB) continue;
      var weightF = total - weightB;
      if (!weightF) break;
      sumB += i * hist[i];
      var meanB = sumB / weightB;
      var meanF = (sum - sumB) / weightF;
      var between = weightB * weightF * (meanB - meanF) * (meanB - meanF);
      if (between > bestVariance) {
        bestVariance = between;
        best = i;
      }
    }
    return best;
  }

  /* Upscale small text, flatten to greyscale and remove light table rules.
     Tesseract copes far better with a clean black-on-white image. */
  function preprocess(bitmap) {
    var width = bitmap.width || bitmap.naturalWidth;
    var height = bitmap.height || bitmap.naturalHeight;
    var maxSide = Math.max(width, height);
    var scale = Math.max(1, Math.min(3, 3200 / maxSide));
    var pixels = width * height * scale * scale;
    if (pixels > 12000000) scale = Math.sqrt(12000000 / (width * height));
    var drawWidth = Math.max(1, Math.round(width * scale));
    var drawHeight = Math.max(1, Math.round(height * scale));
    var pad = Math.round(16 * Math.min(scale, 2));

    var canvas = document.createElement('canvas');
    canvas.width = drawWidth + pad * 2;
    canvas.height = drawHeight + pad * 2;
    var ctx = canvas.getContext('2d', { willReadFrequently: true });
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(bitmap, pad, pad, drawWidth, drawHeight);

    var image = ctx.getImageData(0, 0, canvas.width, canvas.height);
    var data = image.data;
    var total = canvas.width * canvas.height;
    var sum = 0;
    var i;

    for (i = 0; i < data.length; i += 4) {
      var grey = Math.round((data[i] * 299 + data[i + 1] * 587 + data[i + 2] * 114) / 1000);
      data[i] = data[i + 1] = data[i + 2] = grey;
      sum += grey;
    }

    var dark = sum / total < 110;
    if (dark) {
      // Light text on a dark background: invert before thresholding.
      for (i = 0; i < data.length; i += 4) {
        var flipped = 255 - data[i];
        data[i] = data[i + 1] = data[i + 2] = flipped;
      }
    }

    /* Ignore the near-white page when choosing the cut-off. Otherwise a
       screenshot's few percent of ink and light table rules are swamped by
       the background and Otsu picks a threshold that keeps the rules. */
    var hist = new Uint32Array(256);
    var inkPixels = 0;
    for (i = 0; i < data.length; i += 4) {
      var value = data[i];
      if (value < 245) {
        hist[value]++;
        inkPixels++;
      }
    }
    var threshold = inkPixels > total * 0.005 ? otsu(hist, inkPixels) : 127;
    threshold = Math.max(100, Math.min(210, threshold));

    for (i = 0; i < data.length; i += 4) {
      var ink = data[i] < threshold ? 0 : 255;
      data[i] = data[i + 1] = data[i + 2] = ink;
    }
    ctx.putImageData(image, 0, 0);
    return canvas;
  }

  /* ---------------- layout reconstruction ---------------- */

  function median(values) {
    var list = (values || []).filter(function (v) {
      return typeof v === 'number' && isFinite(v);
    }).sort(function (a, b) { return a - b; });
    if (!list.length) return 0;
    var mid = list.length >> 1;
    return list.length % 2 ? list[mid] : (list[mid - 1] + list[mid]) / 2;
  }

  function parseTsv(tsv) {
    var words = [];
    if (!tsv) return words;
    var lines = String(tsv).split(/\r?\n/);
    for (var i = 1; i < lines.length; i++) {
      var cols = lines[i].split('\t');
      if (cols.length < 12 || cols[0] !== '5') continue;
      var text = cols.slice(11).join('\t').trim();
      if (!text) continue;
      var left = +cols[6];
      var top = +cols[7];
      var width = +cols[8];
      var height = +cols[9];
      if (!isFinite(left) || !isFinite(top)) continue;
      words.push({
        block: +cols[2] || 0,
        par: +cols[3] || 0,
        line: +cols[4] || 0,
        word: +cols[5] || 0,
        left: left,
        top: top,
        right: left + width,
        bottom: top + height,
        width: width,
        height: height,
        conf: +cols[10] || 0,
        text: text
      });
    }
    return words;
  }

  function groupLines(words) {
    var seen = {};
    var lines = [];
    words.forEach(function (word) {
      var key = word.block + ':' + word.par + ':' + word.line;
      var line = seen[key];
      if (!line) {
        line = seen[key] = { words: [], top: word.top, bottom: word.bottom };
        lines.push(line);
      }
      line.words.push(word);
      line.top = Math.min(line.top, word.top);
      line.bottom = Math.max(line.bottom, word.bottom);
    });
    lines.forEach(function (line) {
      line.words.sort(function (a, b) { return a.left - b.left; });
    });
    lines.sort(function (a, b) {
      return a.top - b.top || a.words[0].left - b.words[0].left;
    });
    return lines;
  }

  /* Lines from different blocks can sit on the same visual row (especially in
     sparse tables). Merge them so one spreadsheet row stays one table row. */
  function mergeRows(lines) {
    var rows = [];
    lines.forEach(function (line) {
      var target = null;
      for (var i = rows.length - 1; i >= 0 && i >= rows.length - 6; i--) {
        var row = rows[i];
        var overlap = Math.min(row.bottom, line.bottom) - Math.max(row.top, line.top);
        var shortest = Math.min(row.bottom - row.top, line.bottom - line.top);
        if (shortest > 0 && overlap > shortest * 0.6) {
          target = row;
          break;
        }
      }
      if (target) {
        target.words = target.words.concat(line.words);
        target.top = Math.min(target.top, line.top);
        target.bottom = Math.max(target.bottom, line.bottom);
      } else {
        rows.push({ top: line.top, bottom: line.bottom, words: line.words.slice() });
      }
    });
    rows.forEach(function (row) {
      row.words.sort(function (a, b) { return a.left - b.left; });
    });
    return rows;
  }

  function groupCells(words, medianHeight) {
    var sorted = words.slice().sort(function (a, b) { return a.left - b.left; });
    if (!sorted.length) return [];
    var height = medianHeight || median(sorted.map(function (w) { return w.height; })) || 12;
    var split = Math.max(8, height * 0.8);
    var cells = [];
    var current = null;
    sorted.forEach(function (word) {
      if (!current) {
        current = { left: word.left, right: word.right, top: word.top, bottom: word.bottom, words: [word] };
        cells.push(current);
        return;
      }
      var gap = word.left - current.right;
      if (gap > split) {
        current = { left: word.left, right: word.right, top: word.top, bottom: word.bottom, words: [word] };
        cells.push(current);
      } else {
        current.words.push(word);
        current.right = Math.max(current.right, word.right);
        current.top = Math.min(current.top, word.top);
        current.bottom = Math.max(current.bottom, word.bottom);
      }
    });
    cells.forEach(function (cell) {
      cell.text = cell.words.map(function (w) { return w.text; }).join(' ').replace(/\s+/g, ' ').trim();
    });
    return cells;
  }

  function columnFor(cell, header, tolerance) {
    var best = -1;
    var bestOverlap = 0;
    var i;
    for (i = 0; i < header.length; i++) {
      var overlap = Math.min(cell.right, header[i].right) - Math.max(cell.left, header[i].left);
      if (overlap > bestOverlap) {
        bestOverlap = overlap;
        best = i;
      }
    }
    if (best >= 0) return best;
    var center = (cell.left + cell.right) / 2;
    var nearest = -1;
    var nearestDistance = Infinity;
    for (i = 0; i < header.length; i++) {
      var distance = Math.abs(center - (header[i].left + header[i].right) / 2);
      if (distance < nearestDistance) {
        nearestDistance = distance;
        nearest = i;
      }
    }
    return nearestDistance <= tolerance ? nearest : -1;
  }

  function mdCell(text) {
    return String(text == null ? '' : text)
      .replace(/\|/g, '\\|')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function buildTable(rows, medianHeight) {
    if (rows.length < 2) return null;
    var cellRows = rows.map(function (row) { return groupCells(row.words, medianHeight); });
    var headerIndex = -1;
    var best = 0;
    var i;
    for (i = 0; i < cellRows.length; i++) {
      if (cellRows[i].length > best) {
        best = cellRows[i].length;
        headerIndex = i;
      }
    }
    if (best < 2 || headerIndex < 0) return null;

    var header = cellRows[headerIndex];
    var body = cellRows.slice(headerIndex + 1);
    if (!body.length) return null;
    if (header.some(function (cell) { return cell.text.length > 60; })) return null;

    var wideRows = body.filter(function (cells) { return cells.length >= 2; }).length;
    if (best === 2 || best < 8) {
      // A narrow "table" needs real rows with more than one cell. This keeps
      // ordinary prose and forms from being forced into a grid.
      if (wideRows < 2) return null;
    } else if (body.length < 2) {
      return null;
    }

    if (best <= 3) {
      // Two- and three-column prose also lines up in rows. Short labels and
      // values are the difference between a key/value table and paragraphs.
      var headerWords = header.map(function (cell) { return cell.text.split(/\s+/).length; });
      var bodyWords = [];
      body.forEach(function (cells) {
        cells.forEach(function (cell) { bodyWords.push(cell.text.split(/\s+/).length); });
      });
      if (median(headerWords) > 2 || median(bodyWords) > 3) return null;
    }

    var widths = header.map(function (cell) { return cell.right - cell.left; });
    var tolerance = Math.max(24, median(widths) * 0.75);
    var mapped = 0;
    var totalCells = 0;
    body.forEach(function (cells) {
      cells.forEach(function (cell) {
        totalCells++;
        if (columnFor(cell, header, tolerance) >= 0) mapped++;
      });
    });
    if (!totalCells || mapped / totalCells < 0.7) return null;

    var out = [];
    cellRows.slice(0, headerIndex).forEach(function (cells) {
      var line = cells.map(function (cell) { return cell.text; }).join(' ').trim();
      if (line) out.push(line);
    });

    var table = [];
    table.push('| ' + header.map(function (cell) { return mdCell(cell.text); }).join(' | ') + ' |');
    table.push('| ' + header.map(function () { return '---'; }).join(' | ') + ' |');

    var suffix = [];
    body.forEach(function (cells) {
      var cols = new Array(header.length);
      for (var c = 0; c < cols.length; c++) cols[c] = '';
      var unmatched = [];
      cells.forEach(function (cell) {
        var index = columnFor(cell, header, tolerance);
        if (index < 0) {
          unmatched.push(cell.text);
          return;
        }
        cols[index] = cols[index] ? cols[index] + ' ' + cell.text : cell.text;
      });
      var hasValue = cols.some(function (value) { return value; });
      if (!hasValue) {
        var lone = cells.map(function (cell) { return cell.text; }).join(' ').trim();
        if (lone) suffix.push(lone);
        return;
      }
      table.push('| ' + cols.map(mdCell).join(' | ') + ' |');
      if (unmatched.length) suffix.push(unmatched.join(' '));
    });

    out.push(table.join('\n'));
    suffix.forEach(function (line) { out.push(line); });
    return {
      markdown: out.join('\n\n'),
      table: true,
      columns: header.length,
      rows: body.length
    };
  }

  function normalizeText(text) {
    return String(text || '')
      .replace(/\r\n?/g, '\n')
      .split('\n')
      .map(function (line) { return line.replace(/[ \t]+/g, ' ').trim(); })
      .join('\n')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
  }

  function buildMarkdown(tsv, text) {
    var clean = normalizeText(text);
    var words = parseTsv(tsv);
    if (!words.length) {
      return { markdown: clean, text: clean, table: false, words: 0 };
    }
    var rows = mergeRows(groupLines(words));
    var table = buildTable(rows, median(words.map(function (w) { return w.height; })));
    if (table) {
      return {
        markdown: table.markdown,
        text: clean,
        table: true,
        columns: table.columns,
        rows: table.rows,
        words: words.length
      };
    }
    return { markdown: clean, text: clean, table: false, words: words.length };
  }

  /* ---------------- public API ---------------- */

  async function recognize(bytes, name, opts) {
    opts = opts || {};
    var lang = normalizeLang(opts.lang || opts.ocrLang || LANGUAGE);
    progressSink = typeof opts.onProgress === 'function' ? opts.onProgress : null;
    var bitmap = null;
    var canvas = null;
    try {
      bitmap = await decodeImage(bytes, name);
      canvas = preprocess(bitmap);
      if (bitmap.close) bitmap.close();
      bitmap = null;

      var active = await getWorker(lang);
      await active.setParameters({ tessedit_pageseg_mode: '6' });
      var result = await active.recognize(canvas, {}, { text: true, tsv: true });
      var data = result.data || {};
      var built = buildMarkdown(data.tsv, data.text);
      var confidence = typeof data.confidence === 'number' ? data.confidence : 0;
      var hasText = !!(built.text || (built.markdown && built.table));
      var warnings = [];

      if (hasText) {
        warnings.push('Text was extracted from the image with OCR (' + languageName(lang) + '). Recognition is approximate — verify numbers, names and symbols.');
        if (confidence && confidence < 75) {
          warnings.push('Low OCR confidence (' + Math.round(confidence) + '%). The image may be blurry, low-resolution or use a script not covered by the selected OCR language.');
        }
        if (built.table) {
          warnings.push('The table layout was reconstructed from OCR word positions; empty cells and blank columns may be missing.');
        }
      } else {
        warnings.push('OCR found no readable text. The image may be blank, blurry or use a script other than the selected OCR language (' + languageName(lang) + ').');
      }

      return {
        markdown: built.markdown,
        text: built.text,
        table: !!built.table,
        confidence: confidence,
        words: built.words,
        language: lang,
        warnings: warnings
      };
    } finally {
      progressSink = null;
      if (bitmap && bitmap.close) bitmap.close();
      if (canvas) {
        canvas.width = 0;
        canvas.height = 0;
      }
      if (worker) scheduleIdleStop();
    }
  }

  var IMAGE_EXT_RE = /\.(png|jpe?g|gif|webp|bmp|tiff?)$/i;

  /* OCR every embedded image under a ZIP prefix (for example word/media/ or
     ppt/media/) and return the recognized Markdown for each. Runs only when
     the caller explicitly enables it and a DOM is available. */
  async function describeZipImages(zip, prefix, opts) {
    opts = opts || {};
    if (opts.ocrImages !== true) return [];
    if (typeof document === 'undefined') return [];
    var entries = zip.entries.filter(function (e) {
      return !e.dir && prefix.test(e.name) && IMAGE_EXT_RE.test(e.name);
    }).sort(function (a, b) { return a.name.localeCompare(b.name); });
    var limit = Math.min(entries.length, opts.maxImages || 60);
    var out = [];
    for (var i = 0; i < limit; i++) {
      var entry = entries[i];
      var label = entry.name.split('/').pop();
      if (typeof opts.onProgress === 'function') {
        opts.onProgress({ status: 'OCR embedded image ' + (i + 1) + '/' + limit + ': ' + label, progress: 0 });
      }
      try {
        var bytes = await entry.bytes();
        var engine = (D2A.ocr && typeof D2A.ocr.recognize === 'function') ? D2A.ocr.recognize : recognize;
        var res = await engine(bytes, label, {
          lang: opts.ocrLang || opts.lang || LANGUAGE,
          onProgress: (function (n, total, lbl) {
            return function (p) {
              if (typeof opts.onProgress === 'function' && p) {
                opts.onProgress({ status: 'OCR embedded image ' + n + '/' + total + ': ' + lbl + ' — ' + p.status, progress: p.progress });
              }
            };
          })(i + 1, limit, label)
        });
        out.push({
          name: entry.name,
          markdown: res.markdown || res.text || '',
          text: res.text || '',
          confidence: res.confidence,
          warnings: res.warnings || []
        });
      } catch (err) {
        out.push({
          name: entry.name,
          markdown: '',
          text: '',
          error: err && err.message ? err.message : String(err)
        });
      }
    }
    return out;
  }

  function formatImageOcr(results) {
    if (!results || !results.length) return '';
    var lines = ['## Embedded images (OCR)'];
    results.forEach(function (r, idx) {
      lines.push('### Image ' + (idx + 1) + ': ' + r.name);
      if (r.markdown && String(r.markdown).trim()) {
        lines.push(String(r.markdown).trim());
      } else if (r.error) {
        lines.push('_OCR failed: ' + r.error + '_');
      } else {
        lines.push('_(No readable text was found in this image.)_');
      }
    });
    return lines.join('\n\n');
  }

  D2A.ocr = {
    version: VERSION,
    language: LANGUAGE,
    languages: LANGUAGES,
    languageName: languageName,
    normalizeLang: normalizeLang,
    recognize: recognize,
    describeZipImages: describeZipImages,
    formatImageOcr: formatImageOcr,
    parseTsv: parseTsv,
    buildMarkdown: buildMarkdown,
    normalizeText: normalizeText
  };
})(typeof globalThis !== 'undefined' ? globalThis : this);
