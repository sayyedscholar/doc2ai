/* doc2ai — UI controller */
(function () {
  'use strict';

  var D2A = window.D2A;
  var U = D2A.util;
  var MAX_PREVIEW = 300000;

  var $ = function (id) { return document.getElementById(id); };

  var els = {
    dropzone: $('dropzone'),
    fileInput: $('fileInput'),
    folderInput: $('folderInput'),
    addFilesBtn: $('addFilesBtn'),
    addFolderBtn: $('addFolderBtn'),
    queuePanel: $('queuePanel'),
    queueList: $('queueList'),
    queueCount: $('queueCount'),
    clearBtn: $('clearBtn'),
    convertBtn: $('convertBtn'),
    convertLabel: $('convertLabel'),
    progress: $('progress'),
    progressBar: $('progressBar'),
    resultsPanel: $('resultsPanel'),
    resultCount: $('resultCount'),
    stats: $('stats'),
    tabs: $('tabs'),
    resultPath: $('resultPath'),
    preview: $('preview'),
    previewNote: $('previewNote'),
    warnList: $('warnList'),
    copyBtn: $('copyBtn'),
    downloadBtn: $('downloadBtn'),
    downloadAllBtn: $('downloadAllBtn'),
    copyOneBtn: $('copyOneBtn'),
    downloadOneBtn: $('downloadOneBtn'),
    optFrontMatter: $('optFrontMatter'),
    optCompact: $('optCompact'),
    optImageOcr: $('optImageOcr'),
    optBundle: $('optBundle'),
    optManifest: $('optManifest'),
    ocrLang: $('ocrLang'),
    sheetMaxRows: $('sheetMaxRows'),
    sheetMaxCols: $('sheetMaxCols'),
    themeBtn: $('themeBtn'),
    themeIcon: $('themeIcon'),
    toast: $('toast'),
    supportedCount: $('supportedCount')
  };

  var state = {
    queue: [],
    results: [],
    failures: [],
    activeTab: null,
    converting: false,
    startedAt: 0
  };

  var toastTimer = null;

  /* ---------------- helpers ---------------- */

  function toast(message, ms) {
    els.toast.textContent = message;
    els.toast.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { els.toast.classList.remove('show'); }, ms || 2400);
  }

  function tick() {
    return new Promise(function (resolve) { setTimeout(resolve, 0); });
  }

  function fmt(n) {
    return Number(n || 0).toLocaleString();
  }

  function stripFrontMatter(md) {
    if (md.slice(0, 4) !== '---\n') return md;
    var end = md.indexOf('\n---\n', 4);
    if (end < 0) return md;
    return md.slice(end + 5).replace(/^\n+/, '');
  }

  function sourceLabel(entry) {
    return U.baseName(entry.source) || entry.title || 'document';
  }

  /* Same-named files from different folders need distinct labels. Add the
     folder and, when even that is identical, a stable position number. */
  function tabLabel(entry) {
    var base = sourceLabel(entry);
    var same = state.results.filter(function (other) { return sourceLabel(other) === base; });
    if (same.length <= 1) return base;
    var n = same.indexOf(entry) + 1;
    var dir = U.dirName(entry.source);
    var suffix = n > 1 ? ' (' + n + ')' : '';
    return dir ? dir + '/' + base + suffix : base + suffix;
  }

  function downloadName(entry) {
    var reserved = [];
    if (state.results.length > 1 && els.optBundle.checked) reserved.push('bundle.ai.md');
    if (els.optManifest.checked) reserved.push('manifest.ai.json');
    return U.uniqueFileNames(state.results, reserved)[entry.id] || U.safeFileName(U.baseName(entry.output || entry.source));
  }

  var SAVE_CANCELLED = { cancelled: true };

  function makeBlob(data, mime) {
    if (data instanceof Blob) return data;
    if (data instanceof Uint8Array) return new Blob([data], { type: mime || 'application/octet-stream' });
    return new Blob([String(data)], { type: mime || 'text/plain;charset=utf-8' });
  }

  function pickerTypes(filename, mime) {
    if (!mime) return null;
    var extMatch = /\.([a-z0-9]+)$/i.exec(filename);
    if (!extMatch) return null;
    var ext = '.' + extMatch[1].toLowerCase();
    var accept = {};
    accept[mime.split(';')[0]] = [ext];
    return [{ description: ext.slice(1).toUpperCase() + ' file', accept: accept }];
  }

  /* Ask the browser where to save (Downloads by default). Returns a file
     handle, SAVE_CANCELLED, or null when the picker cannot be used. */
  async function chooseSaveTarget(filename, mime) {
    if (typeof window.showSaveFilePicker !== 'function') return null;
    var base = { suggestedName: filename, startIn: 'downloads' };
    var types = pickerTypes(filename, mime);
    try {
      return await window.showSaveFilePicker(types ? { suggestedName: filename, startIn: 'downloads', types: types } : base);
    } catch (e) {
      if (e && e.name === 'AbortError') return SAVE_CANCELLED;
      /* Some browsers reject a MIME/extension pair in "types"; retry without. */
      if (types) {
        try {
          return await window.showSaveFilePicker(base);
        } catch (e2) {
          if (e2 && e2.name === 'AbortError') return SAVE_CANCELLED;
        }
      }
      return null;
    }
  }

  async function writeToHandle(handle, blob) {
    var writable = await handle.createWritable();
    try {
      await writable.write(blob);
      await writable.close();
    } catch (e) {
      try { if (writable.abort) await writable.abort(); } catch (e2) { /* ignore */ }
      throw e;
    }
  }

  function isIOS() {
    var ua = navigator.userAgent || '';
    return /iP(hone|ad|od)/.test(ua) ||
      (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  }

  /* iOS Safari/WebViews sometimes ignore a blob anchor click, so offer the
     native share sheet ("Save to Files") first. */
  async function shareFile(filename, blob) {
    try {
      if (!navigator.share || !navigator.canShare) return null;
      var file = new File([blob], filename, { type: blob.type || 'application/octet-stream' });
      if (!navigator.canShare({ files: [file] })) return null;
      await navigator.share({ files: [file], title: filename });
      return 'shared';
    } catch (e) {
      if (e && e.name === 'AbortError') return 'cancelled';
      return null;
    }
  }

  function anchorDownload(filename, blob) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    a.style.display = 'none';
    document.body.appendChild(a);
    try { a.click(); } catch (e) { /* ignore */ }
    /* Keep the anchor and blob URL alive for a while: removing or revoking
       them too early cancels slower or larger downloads on mobile browsers. */
    setTimeout(function () {
      if (a.parentNode) a.parentNode.removeChild(a);
      URL.revokeObjectURL(url);
    }, 60000);
  }

  async function deliverFile(filename, blob, note) {
    if (isIOS()) {
      var shared = await shareFile(filename, blob);
      if (shared === 'shared') {
        toast('Choose "Save to Files" to save ' + filename, 4200);
        return;
      }
      if (shared === 'cancelled') return;
    }
    if (typeof navigator.msSaveOrOpenBlob === 'function') {
      try {
        navigator.msSaveOrOpenBlob(blob, filename);
        toast('Downloading ' + filename + (note || '') + ' — check your Downloads folder', 4200);
        return;
      } catch (e) { /* fall through */ }
    }
    anchorDownload(filename, blob);
    toast('Downloading ' + filename + (note || '') + ' — check your Downloads folder', 4200);
  }

  /* Save a file through the save picker when available (writes straight to
     the chosen folder, usually Downloads, and skips browser download
     quarantine), otherwise through the normal link/share fallbacks. */
  async function saveFile(filename, data, mime, note) {
    filename = U.safeFileName(filename);
    var blob = makeBlob(data, mime);
    var handle = await chooseSaveTarget(filename, mime);
    if (handle === SAVE_CANCELLED) {
      toast('Save cancelled.', 2400);
      return;
    }
    if (handle) {
      try {
        await writeToHandle(handle, blob);
        toast('Saved ' + (handle.name || filename), 4200);
        return;
      } catch (e) {
        /* Could not write there; fall through to the normal download. */
      }
    }
    await deliverFile(filename, blob, note);
  }

  async function copyText(text) {
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
        return true;
      }
    } catch (e) { /* fall through */ }
    try {
      var ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      var ok = document.execCommand('copy');
      document.body.removeChild(ta);
      return ok;
    } catch (e) {
      return false;
    }
  }

  /* ---------------- queue ---------------- */

  function normalizeFile(file, path) {
    return {
      name: file.name,
      path: path || file.webkitRelativePath || file.name,
      size: file.size || 0,
      raw: file
    };
  }

  function addItems(items) {
    var added = 0;
    var skipped = 0;
    var dupes = 0;

    items.forEach(function (item) {
      if (!item || !item.name) return;
      if (!D2A.convert.isSupported(item.name)) { skipped++; return; }
      var exists = state.queue.some(function (q) {
        if (q.raw && item.raw) {
          if (q.raw === item.raw) return true;
          // Same file added again: same name, size and modification time.
          return q.path === item.path && q.size === item.size &&
            q.raw.lastModified === item.raw.lastModified;
        }
        return q.path === item.path && q.size === item.size;
      });
      if (exists) { dupes++; return; }

      var kind = D2A.convert.kindFor(item.name) || 'unknown';
      state.queue.push({
        id: 'q_' + Math.random().toString(36).slice(2, 9),
        name: item.name,
        path: item.path || item.name,
        size: item.size || 0,
        kind: kind,
        label: D2A.convert.labels[kind] || kind,
        status: 'queued',
        error: '',
        entry: null,
        raw: item.raw
      });
      added++;
    });

    renderQueue();
    if (added) {
      els.queuePanel.hidden = false;
      var msg = added + ' file' + (added === 1 ? '' : 's') + ' added';
      if (skipped) msg += ' · ' + skipped + ' unsupported skipped';
      if (dupes) msg += ' · ' + dupes + ' duplicate' + (dupes === 1 ? '' : 's');
      toast(msg);
    } else if (skipped) {
      toast('No supported files found (' + skipped + ' skipped).');
    } else if (dupes) {
      toast('Already in the queue.');
    }
  }

  function renderQueue() {
    var total = state.queue.length;
    els.queueCount.textContent = String(total);
    els.queueList.textContent = '';

    if (!total) {
      els.queuePanel.hidden = true;
      return;
    }

    state.queue.forEach(function (item) {
      var li = document.createElement('li');
      li.className = 'queue-item';

      var badge = document.createElement('div');
      badge.className = 'file-badge';
      badge.dataset.kind = item.kind;
      badge.textContent = (U.extOf(item.name) || '?').slice(0, 4);
      li.appendChild(badge);

      var main = document.createElement('div');
      main.className = 'file-main';

      var nameEl = document.createElement('div');
      nameEl.className = 'file-name';
      nameEl.textContent = item.name;
      nameEl.title = item.path;
      main.appendChild(nameEl);

      var metaEl = document.createElement('div');
      metaEl.className = 'file-meta';
      var metaParts = [item.label, U.humanBytes(item.size)];
      if (item.path !== item.name) metaParts.push(U.dirName(item.path));
      if (item.entry) {
        metaParts.push('~' + fmt(item.entry.tokens_est) + ' tokens');
        if (item.entry.compact) metaParts.push('compact' + (item.entry.compactSaved ? ' (−' + fmt(item.entry.compactSaved) + ' tokens)' : ''));
        if (item.entry.format === 'image') {
          var structure = item.entry.structure || {};
          if (structure.ocr) metaParts.push(structure.ocrConfidence ? 'OCR ' + structure.ocrConfidence + '%' : 'OCR');
          else metaParts.push('no text layer');
        }
      }
      if (item.error) metaParts.push(item.error);
      metaEl.textContent = metaParts.filter(Boolean).join(' · ');
      main.appendChild(metaEl);
      li.appendChild(main);

      var status = document.createElement('span');
      status.className = 'status';
      status.dataset.s = item.status;
      var labels = { queued: 'Queued', converting: 'Converting', done: 'Ready', error: 'Failed' };
      if (item.status === 'converting') {
        status.textContent = '';
        var sp = document.createElement('span');
        sp.className = 'spinner';
        status.appendChild(sp);
        status.appendChild(document.createTextNode(' ' + (item.progressText || 'Converting')));
      } else {
        status.textContent = labels[item.status] || item.status;
      }
      li.appendChild(status);

      var remove = document.createElement('button');
      remove.className = 'remove-btn';
      remove.type = 'button';
      remove.title = 'Remove';
      remove.setAttribute('aria-label', 'Remove ' + item.name);
      remove.textContent = '×';
      remove.disabled = state.converting;
      remove.addEventListener('click', function (e) {
        e.stopPropagation();
        state.queue = state.queue.filter(function (q) { return q.id !== item.id; });
        state.results = state.results.filter(function (r) { return r.queueId !== item.id; });
        state.failures = state.failures.filter(function (f) { return f.path !== item.path; });
        renderQueue();
        renderResults();
      });
      li.appendChild(remove);

      if (item.status === 'done' && item.entry) {
        li.classList.add('clickable');
        li.title = 'Show ' + item.name + ' in the preview';
        li.addEventListener('click', function () {
          state.activeTab = 'doc:' + item.entry.id;
          renderResults();
          els.resultsPanel.scrollIntoView({ behavior: 'smooth', block: 'start' });
        });
      }

      els.queueList.appendChild(li);
    });

    var pending = state.queue.filter(function (q) { return q.status !== 'done'; }).length;
    els.convertLabel.textContent = state.converting
      ? 'Converting…'
      : pending === 1 ? 'Convert 1 file' : 'Convert ' + pending + ' files';
    els.convertBtn.disabled = state.converting || pending === 0;
  }

  /* ---------------- conversion ---------------- */

  async function convertAll() {
    if (state.converting) return;
    var pending = state.queue.filter(function (q) { return q.status !== 'done'; });
    if (!pending.length) {
      toast('Everything in the queue is already converted.');
      return;
    }

    state.converting = true;
    state.startedAt = Date.now();
    els.progress.hidden = false;
    els.progressBar.style.width = '0%';
    renderQueue();

    var done = 0;
    for (var i = 0; i < pending.length; i++) {
      var item = pending[i];
      item.status = 'converting';
      renderQueue();
      await tick();

      var lastPaint = 0;
      try {
        var entry = await D2A.convert.convertFile(
          {
            name: item.name,
            path: item.path,
            size: item.size,
            arrayBuffer: function (raw) {
              return raw.arrayBuffer();
            }.bind(null, item.raw)
          },
          {
            compact: !!(els.optCompact && els.optCompact.checked),
            ocrImages: !!(els.optImageOcr && els.optImageOcr.checked),
            ocrLang: els.ocrLang ? els.ocrLang.value : 'eng',
            maxRows: els.sheetMaxRows && els.sheetMaxRows.value !== '' ? Number(els.sheetMaxRows.value) : 0,
            maxCols: els.sheetMaxCols && els.sheetMaxCols.value !== '' ? Number(els.sheetMaxCols.value) : 0,
            onProgress: function (progress) {
              item.progressText = progress.status + (progress.progress > 0 && progress.progress < 1 ? ' ' + Math.round(progress.progress * 100) + '%' : '');
              var now = Date.now();
              if (now - lastPaint > 150) {
                lastPaint = now;
                renderQueue();
              }
            }
          }
        );
        entry.queueId = item.id;
        entry.sourcePath = item.path;
        if (!els.optFrontMatter.checked) entry.aiMarkdown = stripFrontMatter(entry.aiMarkdown);
        item.entry = entry;
        item.progressText = '';
        item.status = 'done';
        state.results.push(entry);
      } catch (err) {
        item.progressText = '';
        item.status = 'error';
        item.error = err && err.message ? err.message : String(err);
        state.failures.push({ path: item.path, error: item.error });
      }

      done++;
      els.progressBar.style.width = Math.round((done / pending.length) * 100) + '%';
      renderQueue();
      await tick();
    }

    state.converting = false;
    els.progress.hidden = true;
    renderQueue();

    var okCount = state.results.length;
    var failCount = state.failures.length;
    if (okCount) {
      renderResults();
      els.resultsPanel.hidden = false;
      els.resultsPanel.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
    if (failCount) {
      toast(okCount + ' converted · ' + failCount + ' failed. See the queue for details.', 4200);
    } else if (okCount) {
      toast('Converted ' + okCount + ' document' + (okCount === 1 ? '' : 's') + ' in ' + ((Date.now() - state.startedAt) / 1000).toFixed(1) + 's');
    }
  }

  /* ---------------- results ---------------- */

  function currentBundle() {
    return D2A.convert.buildBundle(state.results, { name: state.results.length + ' documents' });
  }

  function currentManifest() {
    return JSON.stringify(D2A.convert.buildManifest(state.results, state.failures), null, 2);
  }

  function availableTabs() {
    var tabs = [];
    state.results.forEach(function (entry) {
      tabs.push({ id: 'doc:' + entry.id, label: tabLabel(entry), kind: 'doc', entry: entry });
    });
    if (state.results.length > 1 && els.optBundle.checked) {
      tabs.push({ id: 'bundle', label: 'Bundle', kind: 'bundle' });
    }
    if (els.optManifest.checked) {
      tabs.push({ id: 'manifest', label: 'Manifest', kind: 'manifest' });
    }
    return tabs;
  }

  function renderResults() {
    if (!state.results.length) {
      els.resultsPanel.hidden = true;
      return;
    }
    els.resultsPanel.hidden = false;

    var words = 0;
    var tokens = 0;
    var saved = 0;
    state.results.forEach(function (e) {
      words += e.words || 0;
      tokens += e.tokens_est || 0;
      if (e.compactSaved) saved += e.compactSaved;
    });

    els.resultCount.textContent = String(state.results.length);
    els.stats.textContent = '';
    var statPairs = [
      [state.results.length, 'documents'],
      [fmt(words), 'words'],
      ['~' + fmt(tokens), 'tokens'],
      [((Date.now() - state.startedAt) / 1000).toFixed(1) + 's', 'total time']
    ];
    if (saved) statPairs.splice(3, 0, ['−' + fmt(saved), 'tokens saved (compact)']);
    statPairs.forEach(function (pair) {
      var div = document.createElement('div');
      div.className = 'stat';
      var b = document.createElement('b');
      b.textContent = String(pair[0]);
      var s = document.createElement('span');
      s.textContent = pair[1];
      div.appendChild(b);
      div.appendChild(s);
      els.stats.appendChild(div);
    });

    var tabs = availableTabs();
    if (!tabs.some(function (t) { return t.id === state.activeTab; })) {
      state.activeTab = tabs.length ? tabs[0].id : null;
    }

    els.tabs.textContent = '';
    tabs.forEach(function (tab) {
      var btn = document.createElement('button');
      btn.className = 'tab' + (tab.id === state.activeTab ? ' active' : '');
      btn.type = 'button';
      var tabTitle = tab.kind === 'doc'
        ? tab.entry.source + ' → ' + tab.entry.output
        : tab.label;
      btn.title = tabTitle;
      btn.setAttribute('aria-label', 'Show ' + tabTitle);
      var dot = document.createElement('span');
      dot.className = 'tab-dot';
      btn.appendChild(dot);
      btn.appendChild(document.createTextNode(tab.label));
      btn.addEventListener('click', function () {
        state.activeTab = tab.id;
        renderResults();
      });
      els.tabs.appendChild(btn);
    });

    showActive(tabs);
  }

  function showActive(tabs) {
    var tab = tabs.filter(function (t) { return t.id === state.activeTab; })[0] || tabs[0];
    els.previewNote.hidden = true;
    els.warnList.hidden = true;
    els.warnList.textContent = '';

    if (!tab) {
      els.preview.textContent = '—';
      els.resultPath.textContent = '—';
      return;
    }

    var text = '';
    var label = '';
    var warnings = [];

    if (tab.kind === 'doc') {
      text = tab.entry.aiMarkdown;
      label = tab.entry.source + ' → ' + tab.entry.output;
      warnings = tab.entry.notes || [];
    } else if (tab.kind === 'bundle') {
      text = currentBundle();
      label = 'bundle.ai.md';
    } else {
      text = currentManifest();
      label = 'manifest.ai.json';
    }

    els.resultPath.textContent = label;

    if (text.length > MAX_PREVIEW) {
      els.preview.textContent = text.slice(0, MAX_PREVIEW);
      els.previewNote.hidden = false;
      els.previewNote.textContent = 'Preview truncated at ' + fmt(MAX_PREVIEW) + ' characters. The downloaded file contains the complete output (' + U.humanBytes(text.length) + ').';
    } else {
      els.preview.textContent = text;
    }

    if (warnings.length) {
      els.warnList.hidden = false;
      warnings.forEach(function (w) {
        var li = document.createElement('li');
        li.textContent = w;
        els.warnList.appendChild(li);
      });
    }

    els.preview.scrollTop = 0;
  }

  function activeTabObject() {
    return availableTabs().filter(function (t) { return t.id === state.activeTab; })[0] || null;
  }

  /* ---------------- actions ---------------- */

  async function downloadActive() {
    var tab = activeTabObject();
    if (!tab) {
      toast('Select a file tab first.');
      return;
    }
    if (tab.kind === 'doc') {
      await saveFile(downloadName(tab.entry), tab.entry.aiMarkdown, 'text/markdown;charset=utf-8');
    } else if (tab.kind === 'bundle') {
      await saveFile('bundle.ai.md', currentBundle(), 'text/markdown;charset=utf-8');
    } else {
      await saveFile('manifest.ai.json', currentManifest(), 'application/json;charset=utf-8');
    }
  }

  /* Ask for the destination before building the archive (keeps the click's
     user activation valid for the picker), then write it directly. Browsers
     without the File System Access API use the normal download fallbacks. */
  async function downloadAll() {
    if (!state.results.length) return;
    var opts = {
      name: state.results.length + ' documents',
      includeBundle: els.optBundle.checked,
      includeManifest: els.optManifest.checked
    };
    var filename = 'doc2ai-output.zip';
    var handle = await chooseSaveTarget(filename, 'application/zip');
    if (handle === SAVE_CANCELLED) {
      toast('ZIP save cancelled — click Download ZIP to try again.', 3400);
      return;
    }

    var bytes;
    try {
      bytes = D2A.convert.buildOutputZip(state.results, state.failures, opts);
    } catch (e) {
      toast('Could not build the ZIP: ' + (e && e.message ? e.message : e), 6000);
      return;
    }

    var blob = makeBlob(bytes, 'application/zip');
    var note = ' (' + state.results.length + ' file' + (state.results.length === 1 ? '' : 's') + ')';
    if (handle) {
      try {
        await writeToHandle(handle, blob);
        toast('Saved ' + (handle.name || filename) + note, 4200);
        return;
      } catch (e) {
        /* Could not write there; fall through to a regular download. */
      }
    }

    await deliverFile(filename, blob, note);
  }

  async function copyActive() {
    var tab = activeTabObject();
    if (!tab) {
      toast('Select a file tab first.');
      return;
    }
    var text = tab.kind === 'doc' ? tab.entry.aiMarkdown : tab.kind === 'bundle' ? currentBundle() : currentManifest();
    var label = tab.kind === 'doc' ? sourceLabel(tab.entry) : tab.label;
    var ok = await copyText(text);
    toast(ok ? 'Copied ' + label : 'Copy failed — use Download instead', 3400);
  }

  /* ---------------- drag & drop ---------------- */

  function walkEntry(entry, prefix, out) {
    return new Promise(function (resolve) {
      if (!entry) return resolve();
      if (entry.isFile) {
        entry.file(function (file) {
          out.push(normalizeFile(file, prefix + file.name));
          resolve();
        }, function () { resolve(); });
        return;
      }
      if (entry.isDirectory) {
        var reader = entry.createReader();
        var all = [];
        var readBatch = function () {
          reader.readEntries(function (batch) {
            if (!batch.length) {
              Promise.all(all.map(function (child) { return walkEntry(child, prefix + entry.name + '/', out); })).then(function () { resolve(); });
              return;
            }
            all = all.concat(Array.prototype.slice.call(batch));
            readBatch();
          }, function () { resolve(); });
        };
        readBatch();
        return;
      }
      resolve();
    });
  }

  async function handleDrop(event) {
    event.preventDefault();
    event.stopPropagation();
    els.dropzone.classList.remove('dragging');

    var dt = event.dataTransfer;
    if (!dt) return;

    var items = dt.items ? Array.prototype.slice.call(dt.items) : [];
    var entries = items.map(function (item) {
      try { return item.webkitGetAsEntry ? item.webkitGetAsEntry() : null; } catch (e) { return null; }
    }).filter(Boolean);

    if (!entries.length) {
      if (dt.files && dt.files.length) {
        addItems(Array.prototype.map.call(dt.files, function (f) { return normalizeFile(f); }));
      }
      return;
    }

    toast('Reading dropped items…', 1200);
    var files = [];
    for (var i = 0; i < entries.length; i++) {
      await walkEntry(entries[i], '', files);
    }
    addItems(files);
  }

  var dragDepth = 0;

  window.addEventListener('dragenter', function (e) {
    if (!e.dataTransfer || Array.prototype.indexOf.call(e.dataTransfer.types || [], 'Files') < 0) return;
    dragDepth++;
    els.dropzone.classList.add('dragging');
  });

  window.addEventListener('dragover', function (e) {
    if (e.dataTransfer) e.preventDefault();
  });

  window.addEventListener('dragleave', function () {
    dragDepth = Math.max(0, dragDepth - 1);
    if (!dragDepth) els.dropzone.classList.remove('dragging');
  });

  window.addEventListener('drop', function (e) {
    dragDepth = 0;
    if (!e.dataTransfer) return;
    handleDrop(e);
  });

  /* ---------------- theme ---------------- */

  function applyTheme(theme) {
    document.documentElement.dataset.theme = theme;
    try { localStorage.setItem('doc2ai-theme', theme); } catch (e) { /* ignore */ }
    els.themeIcon.innerHTML = theme === 'dark'
      ? '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>'
      : '<path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/>';
  }

  /* ---------------- wiring ---------------- */

  els.addFilesBtn.addEventListener('click', function () { els.fileInput.click(); });
  els.addFolderBtn.addEventListener('click', function () { els.folderInput.click(); });

  els.fileInput.addEventListener('change', function () {
    addItems(Array.prototype.map.call(els.fileInput.files, function (f) { return normalizeFile(f); }));
    els.fileInput.value = '';
  });

  els.folderInput.addEventListener('change', function () {
    addItems(Array.prototype.map.call(els.folderInput.files, function (f) { return normalizeFile(f); }));
    els.folderInput.value = '';
  });

  els.clearBtn.addEventListener('click', function () {
    if (state.converting) return;
    state.queue = [];
    state.results = [];
    state.failures = [];
    state.activeTab = null;
    renderQueue();
    renderResults();
    toast('Cleared');
  });

  els.convertBtn.addEventListener('click', convertAll);
  els.downloadBtn.addEventListener('click', downloadActive);
  els.downloadOneBtn.addEventListener('click', downloadActive);
  els.copyBtn.addEventListener('click', copyActive);
  els.copyOneBtn.addEventListener('click', copyActive);
  els.downloadAllBtn.addEventListener('click', downloadAll);

  [els.optBundle, els.optManifest].forEach(function (el) {
    el.addEventListener('change', function () { renderResults(); });
  });

  els.themeBtn.addEventListener('click', function () {
    applyTheme(document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark');
  });

  document.addEventListener('keydown', function (e) {
    var mod = e.ctrlKey || e.metaKey;
    if (mod && (e.key === 'o' || e.key === 'O')) {
      e.preventDefault();
      els.fileInput.click();
    }
  });

  /* ---------------- boot ---------------- */

  var storedTheme = 'dark';
  try { storedTheme = localStorage.getItem('doc2ai-theme') || 'dark'; } catch (e) { /* ignore */ }
  applyTheme(storedTheme);

  if (els.ocrLang) {
    try {
      var storedLang = localStorage.getItem('doc2ai-ocr-lang');
      if (storedLang && Array.prototype.some.call(els.ocrLang.options, function (o) { return o.value === storedLang; })) {
        els.ocrLang.value = storedLang;
      }
    } catch (e) { /* ignore */ }
    els.ocrLang.addEventListener('change', function () {
      try { localStorage.setItem('doc2ai-ocr-lang', els.ocrLang.value); } catch (e) { /* ignore */ }
    });
  }

  var supported = D2A.convert.supportedList();
  els.supportedCount.textContent = String(supported.length);
  els.supportedCount.title = supported.join(' ');

  renderQueue();
})();
