/* doc2ai — PDF text extractor (pure JS: objects, object streams, ToUnicode CMaps, content streams) */
(function (g) {
  'use strict';
  var D2A = (g.D2A = g.D2A || {});
  var U = D2A.util;

  var WS = { 0: 1, 9: 1, 10: 1, 12: 1, 13: 1, 32: 1 };
  var DELIM = { 40: 1, 41: 1, 60: 1, 62: 1, 91: 1, 93: 1, 123: 1, 125: 1, 47: 1, 37: 1 };

  function isWs(c) { return !!WS[c]; }
  function isDelim(c) { return !!DELIM[c]; }

  /* ---------------- low level values ---------------- */

  function skipWs(s, i) {
    while (i < s.length) {
      var c = s.charCodeAt(i);
      if (isWs(c)) { i++; continue; }
      if (c === 37) { while (i < s.length && s[i] !== '\n' && s[i] !== '\r') i++; continue; }
      break;
    }
    return i;
  }

  function parseValue(s, i) {
    i = skipWs(s, i);
    if (i >= s.length) return { t: 'null', i: i };
    var c = s[i];

    if (c === '/') {
      var j = i + 1;
      while (j < s.length) {
        var cc = s.charCodeAt(j);
        if (isWs(cc) || isDelim(cc)) break;
        j++;
      }
      return { t: 'name', v: s.slice(i + 1, j), i: j };
    }
    if (c === '(') {
      var out = '';
      var depth = 1;
      var k = i + 1;
      while (k < s.length && depth > 0) {
        var ch = s[k];
        if (ch === '\\') {
          var nx = s[k + 1];
          if (nx === 'n') { out += '\n'; k += 2; continue; }
          if (nx === 'r') { out += '\r'; k += 2; continue; }
          if (nx === 't') { out += '\t'; k += 2; continue; }
          if (nx === 'b') { out += '\b'; k += 2; continue; }
          if (nx === 'f') { out += '\f'; k += 2; continue; }
          if (nx >= '0' && nx <= '7') {
            var oct = '';
            var m = k + 1;
            while (m < s.length && oct.length < 3 && s[m] >= '0' && s[m] <= '7') { oct += s[m]; m++; }
            out += String.fromCharCode(parseInt(oct, 8) & 0xff);
            k = m;
            continue;
          }
          if (nx === '\r') { k += s[k + 2] === '\n' ? 3 : 2; continue; }
          if (nx === '\n') { k += 2; continue; }
          out += nx === undefined ? '' : nx;
          k += 2;
          continue;
        }
        if (ch === '(') depth++;
        if (ch === ')') { depth--; if (depth === 0) { k++; break; } }
        out += ch;
        k++;
      }
      return { t: 'str', v: out, i: k };
    }
    if (c === '<') {
      if (s[i + 1] === '<') {
        var dict = {};
        var p = i + 2;
        while (p < s.length) {
          p = skipWs(s, p);
          if (s[p] === '>' && s[p + 1] === '>') { p += 2; break; }
          if (s[p] !== '/') { var skip = parseValue(s, p); if (skip.i <= p) p++; else p = skip.i; continue; }
          var keyVal = parseValue(s, p);
          p = keyVal.i;
          var val = parseValue(s, p);
          p = val.i;
          dict[keyVal.v] = val;
        }
        return { t: 'dict', v: dict, i: p };
      }
      var hex = '';
      var q = i + 1;
      while (q < s.length && s[q] !== '>') {
        var hc = s.charCodeAt(q);
        if (!isWs(hc)) hex += s[q];
        q++;
      }
      return { t: 'str', v: hexToBytes(hex), i: q + 1, hex: true };
    }
    if (c === '[') {
      var arr = [];
      var a = i + 1;
      while (a < s.length) {
        a = skipWs(s, a);
        if (s[a] === ']') { a++; break; }
        var item = parseValue(s, a);
        if (item.i <= a) { a++; continue; }
        arr.push(item);
        a = item.i;
      }
      return { t: 'arr', v: arr, i: a };
    }
    if (c === ']' || c === '>' || c === ')' || c === '}') return { t: 'op', v: c, i: i + 1 };

    var numMatch = /^[+-]?(?:\d+\.?\d*|\.\d+)/.exec(s.slice(i, i + 32));
    if (numMatch) {
      var numEnd = i + numMatch[0].length;
      var save = numEnd;
      var genMatch = /^\s+(\d+)\s+R\b/.exec(s.slice(numEnd, numEnd + 20));
      if (genMatch && /^\d+$/.test(numMatch[0])) {
        return { t: 'ref', v: parseInt(numMatch[0], 10), i: numEnd + genMatch[0].length };
      }
      return { t: 'num', v: parseFloat(numMatch[0]), i: save };
    }

    var w = i;
    while (w < s.length) {
      var wc = s.charCodeAt(w);
      if (isWs(wc) || isDelim(wc)) break;
      w++;
    }
    var word = s.slice(i, w);
    if (!word) return { t: 'op', v: s[i], i: i + 1 };
    if (word === 'true') return { t: 'bool', v: true, i: w };
    if (word === 'false') return { t: 'bool', v: false, i: w };
    if (word === 'null') return { t: 'null', i: w };
    return { t: 'op', v: word, i: w };
  }

  function hexToBytes(hex) {
    var clean = String(hex).replace(/[^0-9A-Fa-f]/g, '');
    if (clean.length % 2) clean += '0';
    var out = '';
    for (var i = 0; i < clean.length; i += 2) out += String.fromCharCode(parseInt(clean.substr(i, 2), 16));
    return out;
  }

  /* ---------------- filters ---------------- */

  async function inflate(bytes, kind) {
    if (!bytes || !bytes.length) return bytes;
    var attempts = kind === 'raw' ? ['deflate-raw', 'deflate'] : ['deflate', 'deflate-raw'];
    for (var a = 0; a < attempts.length; a++) {
      try {
        var ds = new DecompressionStream(attempts[a]);
        var stream = new Blob([bytes]).stream().pipeThrough(ds);
        var buf = await new Response(stream).arrayBuffer();
        return new Uint8Array(buf);
      } catch (e) { /* try next */ }
    }
    return bytes;
  }

  function applyPredictor(data, parms) {
    if (!parms) return data;
    var predictor = parms.Predictor || 1;
    if (predictor < 10) return data;
    var colors = parms.Colors || 1;
    var bpc = parms.BitsPerComponent || 8;
    var columns = parms.Columns || 1;
    var bpp = Math.ceil((colors * bpc) / 8);
    var rowLen = Math.ceil((columns * colors * bpc) / 8);
    var rows = Math.floor(data.length / (rowLen + 1));
    var out = new Uint8Array(rows * rowLen);
    var prev = new Uint8Array(rowLen);
    for (var r = 0; r < rows; r++) {
      var ft = data[r * (rowLen + 1)];
      var row = data.subarray(r * (rowLen + 1) + 1, (r + 1) * (rowLen + 1));
      var cur = new Uint8Array(rowLen);
      for (var x = 0; x < rowLen; x++) {
        var raw = row[x] || 0;
        var left = x >= bpp ? cur[x - bpp] : 0;
        var up = prev[x];
        var upLeft = x >= bpp ? prev[x - bpp] : 0;
        var val = raw;
        if (ft === 1) val = raw + left;
        else if (ft === 2) val = raw + up;
        else if (ft === 3) val = raw + ((left + up) >> 1);
        else if (ft === 4) {
          var pa = Math.abs(up - upLeft);
          var pb = Math.abs(left - upLeft);
          var pc = Math.abs(left + up - 2 * upLeft);
          val = raw + (pa <= pb && pa <= pc ? left : pb <= pc ? up : upLeft);
        }
        cur[x] = val & 0xff;
      }
      out.set(cur, r * rowLen);
      prev = cur;
    }
    return out;
  }

  /* ---------------- document ---------------- */

  function PdfDoc(bytes) {
    this.bytes = bytes;
    this.s = U.latin1(bytes);
    this.objs = new Map();
    this.cache = new Map();
    this.pending = [];
  }

  PdfDoc.prototype.scan = function () {
    var s = this.s;
    var re = /(\d{1,9})\s+(\d{1,5})\s+obj\b/g;
    var m;
    while ((m = re.exec(s))) {
      var num = parseInt(m[1], 10);
      var start = re.lastIndex;
      var endobj = s.indexOf('endobj', start);
      var streamIdx = s.indexOf('stream', start);
      var dictEnd = endobj < 0 ? s.length : endobj;
      var rec = { num: num, dictStr: '', dataStart: -1, dataEnd: -1, lengthRef: null, length: null };

      if (streamIdx >= 0 && streamIdx < dictEnd) {
        rec.dictStr = s.slice(start, streamIdx);
        var ds = streamIdx + 6;
        if (s[ds] === '\r') ds++;
        if (s[ds] === '\n') ds++;
        rec.dataStart = ds;
        var lenNode = parseValue(rec.dictStr, 0);
        var dict = lenNode.t === 'dict' ? lenNode.v : {};
        if (dict.Length) {
          if (dict.Length.t === 'num') rec.length = dict.Length.v;
          else if (dict.Length.t === 'ref') rec.lengthRef = dict.Length.v;
        }
        var es = s.indexOf('endstream', ds);
        rec.dataEnd = es < 0 ? s.length : es;
        // Never let the scanner walk through binary stream data.
        var afterStream = s.indexOf('endobj', rec.dataEnd);
        if (afterStream > 0) re.lastIndex = afterStream + 6;
      } else {
        rec.dictStr = s.slice(start, dictEnd);
        re.lastIndex = Math.max(re.lastIndex, dictEnd + 6);
      }
      this.objs.set(num, rec);
    }
    // Resolve stream lengths now that every object is known.
    var self = this;
    this.objs.forEach(function (rec) {
      if (rec.dataStart < 0) return;
      var len = rec.length;
      if (len == null && rec.lengthRef != null) {
        var target = self.objs.get(rec.lengthRef);
        if (target) {
          var v = parseValue(target.dictStr, 0);
          if (v.t === 'num') len = v.v;
          else if (v.t === 'dict' && v.v.Length && v.v.Length.t === 'num') len = v.v.Length.v;
        }
      }
      if (len == null || len < 0 || rec.dataStart + len > rec.dataEnd + 4) len = rec.dataEnd - rec.dataStart;
      rec.length = len;
      // strip the EOL that precedes "endstream"
      var end = rec.dataStart + len;
      if (rec.dataEnd > end) {
        rec.dataEnd = end;
      }
    });
  };

  /* Objects compressed inside /Type /ObjStm streams (PDF 1.5+). */
  PdfDoc.prototype.expandObjectStreams = async function () {
    var recs = [];
    var self = this;
    this.objs.forEach(function (rec) {
      if (rec.dataStart >= 0 && /\/Type\s*\/ObjStm/.test(rec.dictStr)) recs.push(rec);
    });
    for (var r = 0; r < recs.length; r++) {
      var rec = recs[r];
      var parsed = parseValue(rec.dictStr, 0);
      if (parsed.t !== 'dict') continue;
      var dict = parsed.v;
      var count = dict.N && dict.N.t === 'num' ? dict.N.v : 0;
      var first = dict.First && dict.First.t === 'num' ? dict.First.v : 0;
      var text;
      try {
        text = await self.streamText({
          t: 'dict',
          v: dict,
          stream: self.bytes.subarray(rec.dataStart, rec.dataStart + rec.length)
        });
      } catch (e) {
        continue;
      }
      var header = text.slice(0, first).trim().split(/\s+/);
      for (var i = 0; i < count; i++) {
        var num = parseInt(header[i * 2], 10);
        var off = parseInt(header[i * 2 + 1], 10);
        if (!isFinite(num) || !isFinite(off)) continue;
        var start = first + off;
        var nextOff = i + 1 < count ? parseInt(header[(i + 1) * 2 + 1], 10) : text.length - first;
        var end = first + (isFinite(nextOff) ? nextOff : text.length - first);
        if (self.objs.has(num)) continue;
        self.objs.set(num, {
          num: num,
          dictStr: text.slice(start, end),
          dataStart: -1,
          dataEnd: -1,
          length: null,
          lengthRef: null
        });
      }
    }
    this.cache.clear();
  };

  PdfDoc.prototype.dict = function (num) {    if (this.cache.has(num)) return this.cache.get(num);
    var rec = this.objs.get(num);
    if (!rec) { this.cache.set(num, null); return null; }
    var parsed = parseValue(rec.dictStr, 0);
    var node = parsed.t === 'dict' ? parsed : { t: 'dict', v: {} };
    if (rec.dataStart >= 0) {
      node.streamRec = rec;
      node.stream = this.bytes.subarray(rec.dataStart, rec.dataStart + rec.length);
    }
    this.cache.set(num, node);
    return node;
  };

  PdfDoc.prototype.resolve = function (node, depth) {
    depth = depth || 0;
    if (!node || depth > 12) return node;
    if (node.t === 'ref') return this.dict(node.v);
    return node;
  };

  PdfDoc.prototype.get = function (dictNode, key) {
    var d = this.resolve(dictNode);
    if (!d || d.t !== 'dict') return null;
    return d.v[key] || null;
  };

  PdfDoc.prototype.nameOf = function (node) {
    var n = this.resolve(node);
    return n && n.t === 'name' ? n.v : null;
  };

  PdfDoc.prototype.numOf = function (node) {
    var n = this.resolve(node);
    return n && n.t === 'num' ? n.v : null;
  };

  function filterNames(d) {
    var filter = d.v.Filter;
    if (!filter) return [];
    if (filter.t === 'name') return [filter.v];
    if (filter.t === 'arr') return filter.v.map(function (f) { return f && f.t === 'name' ? f.v : ''; }).filter(Boolean);
    return [];
  }

  /* Decode a stream's bytes through its filters. Image data (DCTDecode /
     JPXDecode) is returned untouched by the caller; text streams only use the
     lossless filters handled here. */
  async function decodeStream(doc, dictNode) {
    var d = doc.resolve(dictNode);
    if (!d || !d.stream) return new Uint8Array(0);
    var data = d.stream;
    var filters = filterNames(d);
    var parms = d.v.DecodeParms || d.v.DP;
    for (var i = 0; i < filters.length; i++) {
      var f = filters[i];
      if (f === 'FlateDecode' || f === 'Fl') {
        data = await inflate(data, 'zlib');
        if (parms) {
          var p = doc.resolve(parms);
          if (p && p.t === 'arr') p = doc.resolve(p.v[i]);
          if (p && p.t === 'dict') {
            data = applyPredictor(data, {
              Predictor: doc.numOf(p.v.Predictor) || 1,
              Colors: doc.numOf(p.v.Colors) || 1,
              BitsPerComponent: doc.numOf(p.v.BitsPerComponent) || 8,
              Columns: doc.numOf(p.v.Columns) || 1
            });
          }
        }
      } else if (f === 'ASCIIHexDecode') {
        data = new Uint8Array(hexToBytes(U.latin1(data)).split('').map(function (c) { return c.charCodeAt(0); }));
      } else if (f === 'ASCII85Decode') {
        data = ascii85(U.latin1(data));
      } else if (f === 'RunLengthDecode' || f === 'RL') {
        data = runLengthDecode(data);
      } else if (f === 'DCTDecode' || f === 'DCT' || f === 'JPXDecode' || f === 'CCITTFaxDecode' || f === 'JBIG2Decode') {
        /* Image codecs handled by the image extractor, not text decoding. */
        return data;
      }
    }
    return data instanceof Uint8Array ? data : new Uint8Array(data || []);
  }

  function runLengthDecode(data) {
    var out = [];
    var i = 0;
    while (i < data.length) {
      var len = data[i++];
      if (len === 128) break;
      if (len < 128) {
        for (var k = 0; k <= len && i < data.length; k++) out.push(data[i++]);
      } else {
        var b = data[i++];
        for (var r = 0; r < 257 - len; r++) out.push(b);
      }
    }
    return new Uint8Array(out);
  }

  PdfDoc.prototype.streamText = async function (dictNode) {
    var data = await decodeStream(this, dictNode);
    return U.latin1(data);
  };
  PdfDoc.prototype.streamBytes = function (dictNode) {
    return decodeStream(this, dictNode);
  };

  /* ---------------- embedded images (scanned PDF OCR fallback) ---------------- */

  function strBytes(str) {
    var out = new Uint8Array(str.length);
    for (var i = 0; i < str.length; i++) out[i] = str.charCodeAt(i) & 255;
    return out;
  }

  var CRC_TABLE = null;
  function crc32(bytes, start, end) {
    if (!CRC_TABLE) {
      CRC_TABLE = new Int32Array(256);
      for (var n = 0; n < 256; n++) {
        var c = n;
        for (var k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        CRC_TABLE[n] = c;
      }
    }
    var crc = -1;
    for (var i = start; i < end; i++) crc = CRC_TABLE[(crc ^ bytes[i]) & 255] ^ (crc >>> 8);
    return (crc ^ -1) >>> 0;
  }

  function adler32(bytes) {
    var a = 1;
    var b = 0;
    for (var i = 0; i < bytes.length; i++) {
      a = (a + bytes[i]) % 65521;
      b = (b + a) % 65521;
    }
    return ((b << 16) | a) >>> 0;
  }

  function concatBytes(parts) {
    var total = 0;
    parts.forEach(function (p) { total += p.length; });
    var out = new Uint8Array(total);
    var off = 0;
    parts.forEach(function (p) { out.set(p, off); off += p.length; });
    return out;
  }

  function pngChunk(type, data) {
    var typeBytes = strBytes(type);
    var body = concatBytes([typeBytes, data]);
    var out = new Uint8Array(12 + data.length);
    var view = new DataView(out.buffer);
    view.setUint32(0, data.length);
    out.set(body, 4);
    view.setUint32(8 + data.length, crc32(out, 4, 8 + data.length));
    return out;
  }

  /* zlib stream using uncompressed ("stored") deflate blocks: no compressor
     dependency, valid for every PNG decoder. */
  function zlibStore(data) {
    var parts = [new Uint8Array([0x78, 0x01])];
    var off = 0;
    do {
      var len = Math.min(65535, data.length - off);
      var final = off + len >= data.length ? 1 : 0;
      var head = new Uint8Array(5);
      head[0] = final;
      head[1] = len & 255;
      head[2] = (len >> 8) & 255;
      head[3] = ~len & 255;
      head[4] = (~len >> 8) & 255;
      parts.push(head, data.subarray(off, off + len));
      off += len;
    } while (off < data.length);
    var check = new Uint8Array(4);
    new DataView(check.buffer).setUint32(0, adler32(data));
    parts.push(check);
    return concatBytes(parts);
  }

  /* Encode 8-bit pixels as PNG: colorType 0 (grey) or 2 (RGB). */
  function encodePng(width, height, pixels, colorType) {
    var channels = colorType === 2 ? 3 : 1;
    var rowLen = width * channels;
    var raw = new Uint8Array((rowLen + 1) * height);
    for (var y = 0; y < height; y++) {
      var dst = y * (rowLen + 1);
      raw[dst] = 0;
      raw.set(pixels.subarray(y * rowLen, y * rowLen + rowLen), dst + 1);
    }
    var ihdr = new Uint8Array(13);
    var iv = new DataView(ihdr.buffer);
    iv.setUint32(0, width);
    iv.setUint32(4, height);
    ihdr[8] = 8;          // bit depth
    ihdr[9] = colorType;  // 0 grey, 2 RGB
    ihdr[10] = 0;
    ihdr[11] = 0;
    ihdr[12] = 0;
    var sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
    return concatBytes([sig, pngChunk('IHDR', ihdr), pngChunk('IDAT', zlibStore(raw)), pngChunk('IEND', new Uint8Array(0))]);
  }

  async function colorSpaceInfo(doc, csNode) {
    var cs = doc.resolve(csNode);
    if (!cs) return null;
    if (cs.t === 'name') {
      var n = cs.v;
      if (n === 'DeviceRGB' || n === 'RGB') return { comps: 3, kind: 'rgb' };
      if (n === 'DeviceGray' || n === 'G') return { comps: 1, kind: 'gray' };
      if (n === 'DeviceCMYK' || n === 'CMYK') return { comps: 4, kind: 'cmyk' };
      return null;
    }
    if (cs.t === 'arr' && cs.v.length) {
      var head = doc.resolve(cs.v[0]);
      var name = head && head.t === 'name' ? head.v : null;
      if (name === 'ICCBased' && cs.v[1]) {
        var profile = doc.resolve(cs.v[1]);
        var count = profile ? doc.numOf(profile.v.N) : null;
        if (count === 1) return { comps: 1, kind: 'gray' };
        if (count === 3) return { comps: 3, kind: 'rgb' };
        if (count === 4) return { comps: 4, kind: 'cmyk' };
        return null;
      }
      if (name === 'CalRGB') return { comps: 3, kind: 'rgb' };
      if (name === 'CalGray') return { comps: 1, kind: 'gray' };
      if (name === 'CalCMYK') return { comps: 4, kind: 'cmyk' };
      if (name === 'Indexed' || name === 'I') {
        var base = await colorSpaceInfo(doc, cs.v[1]);
        if (!base || base.kind === 'indexed') return null;
        var lookupNode = doc.resolve(cs.v[3]);
        var lookup = null;
        if (lookupNode && lookupNode.stream) lookup = await decodeStream(doc, lookupNode);
        else if (lookupNode && lookupNode.t === 'str') lookup = strBytes(lookupNode.v);
        if (!lookup) return null;
        return { comps: 1, kind: 'indexed', base: base, lookup: lookup };
      }
    }
    return null;
  }

  /* Convert decoded PDF image samples to 8-bit RGB + PNG bytes. */
  function rawImageToPng(info, data) {
    var width = info.width;
    var height = info.height;
    var bpc = info.bpc;
    var cs = info.colorSpace;
    var decode = info.decode;
    var channels = cs.comps;
    var rowBytes = Math.ceil((width * channels * bpc) / 8);
    if (!width || !height || data.length < rowBytes * height) return null;

    function invert(channel) {
      if (!decode || decode.length < channels * 2) return false;
      return decode[channel * 2] > decode[channel * 2 + 1];
    }

    var rgb = new Uint8Array(width * height * 3);
    var palette = cs.kind === 'indexed' ? cs.lookup : null;
    var baseComps = cs.kind === 'indexed' ? cs.base.comps : channels;
    var channelsOut = 3;

    for (var y = 0; y < height; y++) {
      var rowStart = y * rowBytes;
      for (var x = 0; x < width; x++) {
        var r = 0, g = 0, b = 0;
        if (cs.kind === 'indexed' && bpc <= 8) {
          var bitPos = x * bpc;
          var byteVal = data[rowStart + (bitPos >> 3)];
          var shift = 8 - bpc - (bitPos & 7);
          var value = (byteVal >> shift) & ((1 << bpc) - 1);
          if (invert(0)) value = ((1 << bpc) - 1) - value;
          var maxIndex = palette ? Math.floor(palette.length / baseComps) - 1 : 0;
          var idx = Math.max(0, Math.min(maxIndex, value));
          var p0 = idx * baseComps;
          if (cs.base.kind === 'rgb') { r = palette[p0]; g = palette[p0 + 1]; b = palette[p0 + 2]; }
          else if (cs.base.kind === 'gray') { r = g = b = palette[p0]; }
          else if (cs.base.kind === 'cmyk') {
            var kk = palette[p0 + 3] / 255;
            r = Math.round(palette[p0] * (1 - kk)); g = Math.round(palette[p0 + 1] * (1 - kk)); b = Math.round(palette[p0 + 2] * (1 - kk));
          }
        } else if (bpc === 8) {
          var off = rowStart + x * channels;
          if (cs.kind === 'gray') {
            var gv = data[off];
            if (invert(0)) gv = 255 - gv;
            r = g = b = gv;
          } else if (cs.kind === 'rgb') {
            r = data[off]; g = data[off + 1]; b = data[off + 2];
            if (invert(0)) r = 255 - r;
            if (invert(1)) g = 255 - g;
            if (invert(2)) b = 255 - b;
          } else if (cs.kind === 'cmyk') {
            var c = data[off], m = data[off + 1], ye = data[off + 2], k = data[off + 3];
            if (invert(0)) c = 255 - c;
            if (invert(1)) m = 255 - m;
            if (invert(2)) ye = 255 - ye;
            if (invert(3)) k = 255 - k;
            r = 255 - Math.min(255, c + k);
            g = 255 - Math.min(255, m + k);
            b = 255 - Math.min(255, ye + k);
          }
        } else if (bpc === 1 && cs.kind === 'gray') {
          var bp = x;
          var bv = (data[rowStart + (bp >> 3)] >> (7 - (bp & 7))) & 1;
          if (invert(0)) bv = 1 - bv;
          r = g = b = bv ? 255 : 0;
        } else {
          return null;
        }
        var dst = (y * width + x) * 3;
        rgb[dst] = r; rgb[dst + 1] = g; rgb[dst + 2] = b;
      }
    }
    return { bytes: encodePng(width, height, rgb, 2), width: width, height: height, mime: 'image/png', name: 'image.png' };
  }

  /* ---------------- CCITT fax (Group 3 / Group 4) decoder ---------------- */

  /* Code tables from ITU-T T.6 (Tables 1, 2 and 3). Each entry is
     [value, bit pattern]. */
  var CCITT_MODE_CODES = [
    [0, '0001'], [1, '001'], [2, '1'], [3, '011'], [4, '000011'],
    [5, '0000011'], [6, '010'], [7, '000010'], [8, '0000010'], [9, '0000001']
  ];
  var CCITT_WHITE_CODES = [
    [0x0000, '00110101'], [0x0001, '000111'], [0x0002, '0111'], [0x0003, '1000'],
    [0x0004, '1011'], [0x0005, '1100'], [0x0006, '1110'], [0x0007, '1111'],
    [0x0008, '10011'], [0x0009, '10100'], [0x000A, '00111'], [0x000B, '01000'],
    [0x000C, '001000'], [0x000D, '000011'], [0x000E, '110100'], [0x000F, '110101'],
    [0x0010, '101010'], [0x0011, '101011'], [0x0012, '0100111'], [0x0013, '0001100'],
    [0x0014, '0001000'], [0x0015, '0010111'], [0x0016, '0000011'], [0x0017, '0000100'],
    [0x0018, '0101000'], [0x0019, '0101011'], [0x001A, '0010011'], [0x001B, '0100100'],
    [0x001C, '0011000'], [0x001D, '00000010'], [0x001E, '00000011'], [0x001F, '00011010'],
    [0x0020, '00011011'], [0x0021, '00010010'], [0x0022, '00010011'], [0x0023, '00010100'],
    [0x0024, '00010101'], [0x0025, '00010110'], [0x0026, '00010111'], [0x0027, '00101000'],
    [0x0028, '00101001'], [0x0029, '00101010'], [0x002A, '00101011'], [0x002B, '00101100'],
    [0x002C, '00101101'], [0x002D, '00000100'], [0x002E, '00000101'], [0x002F, '00001010'],
    [0x0030, '00001011'], [0x0031, '01010010'], [0x0032, '01010011'], [0x0033, '01010100'],
    [0x0034, '01010101'], [0x0035, '00100100'], [0x0036, '00100101'], [0x0037, '01011000'],
    [0x0038, '01011001'], [0x0039, '01011010'], [0x003A, '01011011'], [0x003B, '01001010'],
    [0x003C, '01001011'], [0x003D, '00110010'], [0x003E, '00110011'], [0x003F, '00110100'],
    [0x0040, '11011'], [0x0080, '10010'], [0x00C0, '010111'], [0x0100, '0110111'],
    [0x0140, '00110110'], [0x0180, '00110111'], [0x01C0, '01100100'], [0x0200, '01100101'],
    [0x0240, '01101000'], [0x0280, '01100111'], [0x02C0, '011001100'], [0x0300, '011001101'],
    [0x0340, '011010010'], [0x0380, '011010011'], [0x03C0, '011010100'], [0x0400, '011010101'],
    [0x0440, '011010110'], [0x0480, '011010111'], [0x04C0, '011011000'], [0x0500, '011011001'],
    [0x0540, '011011010'], [0x0580, '011011011'], [0x05C0, '010011000'], [0x0600, '010011001'],
    [0x0640, '010011010'], [0x0680, '011000'], [0x06C0, '010011011'], [0x0700, '00000001000'],
    [0x0740, '00000001100'], [0x0780, '00000001101'], [0x07C0, '000000010010'],
    [0x0800, '000000010011'], [0x0840, '000000010100'], [0x0880, '000000010101'],
    [0x08C0, '000000010110'], [0x0900, '000000010111'], [0x0940, '000000011100'],
    [0x0980, '000000011101'], [0x09C0, '000000011110'], [0x0A00, '000000011111']
  ];
  var CCITT_BLACK_CODES = [
    [0x0000, '0000110111'], [0x0001, '010'], [0x0002, '11'], [0x0003, '10'],
    [0x0004, '011'], [0x0005, '0011'], [0x0006, '0010'], [0x0007, '00011'],
    [0x0008, '000101'], [0x0009, '000100'], [0x000A, '0000100'], [0x000B, '0000101'],
    [0x000C, '0000111'], [0x000D, '00000100'], [0x000E, '00000111'], [0x000F, '000011000'],
    [0x0010, '0000010111'], [0x0011, '0000011000'], [0x0012, '0000001000'],
    [0x0013, '00001100111'], [0x0014, '00001101000'], [0x0015, '00001101100'],
    [0x0016, '00000110111'], [0x0017, '00000101000'], [0x0018, '00000010111'],
    [0x0019, '00000011000'], [0x001A, '000011001010'], [0x001B, '000011001011'],
    [0x001C, '000011001100'], [0x001D, '000011001101'], [0x001E, '000001101000'],
    [0x001F, '000001101001'], [0x0020, '000001101010'], [0x0021, '000001101011'],
    [0x0022, '000011010010'], [0x0023, '000011010011'], [0x0024, '000011010100'],
    [0x0025, '000011010101'], [0x0026, '000011010110'], [0x0027, '000011010111'],
    [0x0028, '000001101100'], [0x0029, '000001101101'], [0x002A, '000011011010'],
    [0x002B, '000011011011'], [0x002C, '000001010100'], [0x002D, '000001010101'],
    [0x002E, '000001010110'], [0x002F, '000001010111'], [0x0030, '000001100100'],
    [0x0031, '000001100101'], [0x0032, '000001010010'], [0x0033, '000001010011'],
    [0x0034, '000000100100'], [0x0035, '000000110111'], [0x0036, '000000111000'],
    [0x0037, '000000100111'], [0x0038, '000000101000'], [0x0039, '000001011000'],
    [0x003A, '000001011001'], [0x003B, '000000101011'], [0x003C, '000000101100'],
    [0x003D, '000001011010'], [0x003E, '000001100110'], [0x003F, '000001100111'],
    [0x0040, '0000001111'], [0x0080, '000011001000'], [0x00C0, '000011001001'],
    [0x0100, '000001011011'], [0x0140, '000000110011'], [0x0180, '000000110100'],
    [0x01C0, '000000110101'], [0x0200, '0000001101100'], [0x0240, '0000001101101'],
    [0x0280, '0000001001010'], [0x02C0, '0000001001011'], [0x0300, '0000001001100'],
    [0x0340, '0000001001101'], [0x0380, '0000001110010'], [0x03C0, '0000001110011'],
    [0x0400, '0000001110100'], [0x0440, '0000001110101'], [0x0480, '0000001110110'],
    [0x04C0, '0000001110111'], [0x0500, '0000001010010'], [0x0540, '0000001010011'],
    [0x0580, '0000001010100'], [0x05C0, '0000001010101'], [0x0600, '0000001011010'],
    [0x0640, '0000001011011'], [0x0680, '0000001100100'], [0x06C0, '0000001100101'],
    [0x0700, '00000001000'], [0x0740, '00000001100'], [0x0780, '00000001101'],
    [0x07C0, '000000010010'], [0x0800, '000000010011'], [0x0840, '000000010100'],
    [0x0880, '000000010101'], [0x08C0, '000000010110'], [0x0900, '000000010111'],
    [0x0940, '000000011100'], [0x0980, '000000011101'], [0x09C0, '000000011110'],
    [0x0A00, '000000011111']
  ];

  var CCITT_TREES = null;

  function buildCcittTree(codes) {
    var nodes = [null, { c0: 0, c1: 0, val: -1 }];
    for (var i = 0; i < codes.length; i++) {
      var node = 1;
      var bits = codes[i][1];
      for (var j = 0; j < bits.length; j++) {
        var bit = bits.charCodeAt(j) === 49 ? 1 : 0;
        var key = bit ? 'c1' : 'c0';
        if (!nodes[node][key]) {
          nodes.push({ c0: 0, c1: 0, val: -1 });
          nodes[node][key] = nodes.length - 1;
        }
        node = nodes[node][key];
      }
      nodes[node].val = codes[i][0];
    }
    return nodes;
  }

  function ccittTrees() {
    if (CCITT_TREES) return CCITT_TREES;
    CCITT_TREES = {
      mode: buildCcittTree(CCITT_MODE_CODES),
      white: buildCcittTree(CCITT_WHITE_CODES),
      black: buildCcittTree(CCITT_BLACK_CODES)
    };
    return CCITT_TREES;
  }

  function CcittBits(bytes) {
    this.bytes = bytes;
    this.pos = 0;
    this.length = bytes.length * 8;
  }
  CcittBits.prototype.readBit = function () {
    if (this.pos >= this.length) return -1;
    var b = (this.bytes[this.pos >> 3] >> (7 - (this.pos & 7))) & 1;
    this.pos++;
    return b;
  };
  CcittBits.prototype.peekBit = function () {
    if (this.pos >= this.length) return -1;
    return (this.bytes[this.pos >> 3] >> (7 - (this.pos & 7))) & 1;
  };
  CcittBits.prototype.skip = function (n) { this.pos += n; };
  CcittBits.prototype.alignByte = function () {
    var rem = this.pos & 7;
    if (rem) this.pos += 8 - rem;
  };

  function decodeCcittCode(bits, tree) {
    var node = 1;
    for (;;) {
      var bit = bits.readBit();
      if (bit < 0) throw new Error('Incomplete CCITT code');
      node = bit ? tree[node].c1 : tree[node].c0;
      if (!node) throw new Error('Invalid CCITT code');
      if (tree[node].val >= 0) return tree[node].val;
    }
  }

  /* Decode CCITT Group 3 (K >= 0) or Group 4 (K < 0) data into packed
     1-bit pixels (MSB first, 1 = white unless blackIs1 is set). */
  function decodeCcittFax(data, opts) {
    opts = opts || {};
    var width = opts.width | 0;
    var height = opts.height | 0;
    if (width <= 0 || height <= 0 || width > 100000 || height > 200000) return null;
    if (width * height > 80000000) return null;
    var k = typeof opts.k === 'number' ? opts.k : 0;
    var blackIs1 = !!opts.blackIs1;
    var align = !!opts.encodedByteAlign;
    var trees = ccittTrees();
    var bits = new CcittBits(data);
    var pixels = new Uint8Array(width * height);
    var prev = null;

    function consumeEOL() {
      var save = bits.pos;
      var zeros = 0;
      while (zeros < 24) {
        var b = bits.peekBit();
        if (b < 0) { bits.pos = save; return false; }
        if (b === 0) { zeros++; bits.skip(1); continue; }
        if (zeros >= 11) { bits.skip(1); return true; }
        bits.pos = save;
        return false;
      }
      bits.pos = save;
      return false;
    }

    function fill(offset, from, to, white) {
      var v = white ? 1 : 0;
      for (var i = from; i < to; i++) pixels[offset + i] = v;
    }

    function decode1DRow(offset) {
      var x = 0;
      var white = true;
      while (x < width) {
        var tree = white ? trees.white : trees.black;
        var run = 0;
        for (;;) {
          var n = decodeCcittCode(bits, tree);
          run += n;
          if (n < 64) break;
          if (run > width + 2560) throw new Error('CCITT run too long');
        }
        if (x + run > width) throw new Error('CCITT run overflows row');
        fill(offset, x, x + run, white);
        x += run;
        white = !white;
      }
    }

    function decode2DRow(offset, prevRow) {
      var x = 0;
      var white = true;
      var atStart = true;
      function findB(whichB2) {
        if (!prevRow) return width;
        var i = x;
        if (atStart) {
          while (i < width && prevRow[i] === 1) i++;
          if (whichB2) while (i < width && prevRow[i] === 0) i++;
          return i;
        }
        var opposite = white ? 0 : 1;
        while (i < width && prevRow[i] === opposite) i++;
        var pen = white ? 1 : 0;
        while (i < width && prevRow[i] === pen) i++;
        if (whichB2) {
          while (i < width && prevRow[i] === opposite) i++;
        }
        return i;
      }
      function decodeRun2D() {
        var tree = white ? trees.white : trees.black;
        var run = 0;
        for (;;) {
          var n = decodeCcittCode(bits, tree);
          run += n;
          if (n < 64) break;
        }
        if (x + run > width) throw new Error('CCITT run overflows row');
        fill(offset, x, x + run, white);
        x += run;
        white = !white;
      }
      while (x < width) {
        var mode = decodeCcittCode(bits, trees.mode);
        if (mode === 0) {
          var b2 = findB(true);
          if (b2 < x || b2 > width) throw new Error('Invalid CCITT pass');
          fill(offset, x, b2, white);
          x = b2;
        } else if (mode === 1) {
          decodeRun2D();
          decodeRun2D();
        } else if (mode >= 2 && mode <= 8) {
          var deltas = [0, 0, 0, 1, 2, 3, -1, -2, -3];
          var a1 = findB(false) + deltas[mode];
          if (a1 < x || a1 > width) throw new Error('Invalid CCITT vertical mode');
          fill(offset, x, a1, white);
          x = a1;
          white = !white;
        } else {
          throw new Error('Unsupported CCITT mode');
        }
        atStart = false;
      }
    }

    for (var y = 0; y < height; y++) {
      var offset = y * width;
      if (align) bits.alignByte();
      if (k < 0) {
        decode2DRow(offset, prev);
      } else if (k > 0) {
        var eol = consumeEOL();
        var tag = eol ? bits.readBit() : 1;
        if (tag === 0) decode2DRow(offset, prev);
        else decode1DRow(offset);
      } else {
        consumeEOL();
        decode1DRow(offset);
        consumeEOL();
        /* Some single-stripe Group 3 streams end with an RTC of six EOLs;
           they are ignored because the row count is already satisfied. */
      }
      prev = pixels.subarray(offset, offset + width);
    }

    var rowBytes = (width + 7) >> 3;
    var out = new Uint8Array(rowBytes * height);
    for (var yy = 0; yy < height; yy++) {
      var src = yy * width;
      var dst = yy * rowBytes;
      for (var xx = 0; xx < width; xx++) {
        var bit = pixels[src + xx];
        if (blackIs1) bit = 1 - bit;
        if (bit) out[dst + (xx >> 3)] |= 0x80 >> (xx & 7);
      }
    }
    return out;
  }

  function decodeParmsAt(doc, obj, filterIndex) {
    var raw = obj.v.DecodeParms || obj.v.DP;
    if (!raw) return null;
    var node = doc.resolve(raw);
    if (!node) return null;
    if (node.t === 'arr') node = doc.resolve(node.v[filterIndex]);
    return node && node.t === 'dict' ? node : null;
  }

  /* Find image XObjects referenced by a page (directly or inside form
     XObjects). Returns the decodable images sorted largest first. */
  async function extractPageImages(doc, page) {
    var found = [];
    var seen = new Set();

    async function scanResources(resources, depth) {
      if (!resources || depth > 3) return;
      var xobjects = doc.get(resources, 'XObject');
      var dict = doc.resolve(xobjects);
      if (!dict || dict.t !== 'dict') return;
      var names = Object.keys(dict.v);
      for (var i = 0; i < names.length; i++) {
        var ref = dict.v[names[i]];
        var obj = doc.resolve(ref);
        if (!obj) continue;
        var id = ref && ref.t === 'ref' ? ref.v : null;
        if (id != null) {
          if (seen.has(id)) continue;
          seen.add(id);
        }
        var subtype = doc.nameOf(obj.v.Subtype);
        if (subtype === 'Form') {
          await scanResources(obj.v.Resources, depth + 1);
          continue;
        }
        if (subtype !== 'Image') continue;
        var width = doc.numOf(obj.v.Width);
        var height = doc.numOf(obj.v.Height);
        if (!width || !height) continue;
        var filters = filterNames(obj);
        var raw = obj.stream || new Uint8Array(0);
        if (filters.indexOf('DCTDecode') >= 0 || filters.indexOf('DCT') >= 0) {
          found.push({ bytes: raw, width: width, height: height, area: width * height, mime: 'image/jpeg', name: 'image.jpg' });
          continue;
        }
        var faxIdx = -1;
        for (var fi = 0; fi < filters.length; fi++) {
          if (filters[fi] === 'CCITTFaxDecode' || filters[fi] === 'CCF') { faxIdx = fi; break; }
        }
        if (faxIdx >= 0) {
          try {
            var faxData = await decodeStream(doc, obj);
            var faxParms = decodeParmsAt(doc, obj, faxIdx);
            var faxK = 0, faxCols = width, faxRows = height, faxBlack = false, faxAlign = false;
            if (faxParms) {
              var kNode = doc.resolve(faxParms.v.K);
              if (kNode && kNode.t === 'num') faxK = kNode.v;
              var cNode = doc.resolve(faxParms.v.Columns);
              if (cNode && cNode.t === 'num' && cNode.v > 0) faxCols = cNode.v;
              var rNode = doc.resolve(faxParms.v.Rows);
              if (rNode && rNode.t === 'num' && rNode.v > 0) faxRows = rNode.v;
              var bNode = doc.resolve(faxParms.v.BlackIs1);
              if (bNode && ((bNode.t === 'bool' && bNode.v) || (bNode.t === 'num' && bNode.v !== 0))) faxBlack = true;
              var aNode = doc.resolve(faxParms.v.EncodedByteAlign);
              if (aNode && ((aNode.t === 'bool' && aNode.v) || (aNode.t === 'num' && aNode.v !== 0))) faxAlign = true;
            }
            var faxBytes = decodeCcittFax(faxData, {
              width: faxCols,
              height: faxRows,
              k: faxK,
              blackIs1: faxBlack,
              encodedByteAlign: faxAlign
            });
            if (faxBytes) {
              var faxPng = rawImageToPng({
                width: faxCols,
                height: faxRows,
                bpc: 1,
                colorSpace: { comps: 1, kind: 'gray' },
                decode: faxBlack ? [1, 0] : [0, 1]
              }, faxBytes);
              if (faxPng) {
                faxPng.area = faxCols * faxRows;
                found.push(faxPng);
              }
            }
          } catch (e) { /* skip undecodable fax image */ }
          continue;
        }
        if (filters.indexOf('JPXDecode') >= 0 || filters.indexOf('JBIG2Decode') >= 0) continue;
        try {
          var data = await decodeStream(doc, obj);
          var cs = await colorSpaceInfo(doc, obj.v.ColorSpace);
          if (!cs) continue;
          var decodeNode = doc.resolve(obj.v.Decode);
          var decode = null;
          if (decodeNode && decodeNode.t === 'arr') {
            decode = decodeNode.v.map(function (v) { return v && v.t === 'num' ? v.v : null; });
          }
          var info = {
            width: width,
            height: height,
            bpc: doc.numOf(obj.v.BitsPerComponent) || 8,
            colorSpace: cs,
            decode: decode
          };
          var png = rawImageToPng(info, data);
          if (png) {
            png.area = width * height;
            found.push(png);
          }
        } catch (e) { /* skip undecodable image */ }
      }
    }

    await scanResources(page.resources, 0);
    found.sort(function (a, b) { return b.area - a.area; });
    return found;
  }

  function ascii85(str) {
    var out = [];
    var i = 0;
    while (i < str.length) {
      if (str[i] === '~') break;
      if (/\s/.test(str[i])) { i++; continue; }
      if (str[i] === 'z') { out.push(0, 0, 0, 0); i++; continue; }
      var group = [];
      while (group.length < 5 && i < str.length && !/\s/.test(str[i]) && str[i] !== '~') {
        group.push(str.charCodeAt(i) - 33);
        i++;
      }
      while (group.length < 5) group.push(84);
      var val = 0;
      for (var k = 0; k < 5; k++) val = val * 85 + group[k];
      out.push((val >>> 24) & 255, (val >>> 16) & 255, (val >>> 8) & 255, val & 255);
    }
    return new Uint8Array(out);
  }

  PdfDoc.prototype.pages = function () {
    var self = this;
    var pages = [];
    var visited = new Set();

    function walk(node, inherited) {
      var d = self.resolve(node);
      if (!d || d.t !== 'dict') return;
      var key = d.streamRec ? d.streamRec.num : null;
      if (key != null) {
        if (visited.has(key)) return;
        visited.add(key);
      }
      var type = self.nameOf(d.v.Type);
      var res = d.v.Resources || inherited;
      if (type === 'Pages' || d.v.Kids) {
        var kids = self.resolve(d.v.Kids);
        if (kids && kids.t === 'arr') {
          kids.v.forEach(function (kid) { walk(kid, res); });
        }
        return;
      }
      if (type === 'Page' || d.v.Contents || d.v.MediaBox) {
        pages.push({ dict: d, resources: res, num: key });
      }
    }

    var catalog = null;
    var self2 = this;
    this.objs.forEach(function (rec) {
      if (catalog) return;
      if (/\/Type\s*\/Catalog/.test(rec.dictStr)) catalog = self2.dict(rec.num);
    });
    if (catalog) walk(catalog.v.Pages, catalog.v.Resources);
    if (!pages.length) {
      this.objs.forEach(function (rec) {
        if (/\/Type\s*\/Page[^s]/.test(rec.dictStr)) {
          var d = self2.dict(rec.num);
          pages.push({ dict: d, resources: d.v.Resources, num: rec.num });
        }
      });
    }
    return pages;
  };

  /* ---------------- fonts / CMaps ---------------- */

  var GLYPHS = {
    space: ' ', exclam: '!', quotedbl: '"', numbersign: '#', dollar: '$', percent: '%',
    ampersand: '&', quotesingle: "'", parenleft: '(', parenright: ')', asterisk: '*',
    plus: '+', comma: ',', hyphen: '-', period: '.', slash: '/', zero: '0', one: '1',
    two: '2', three: '3', four: '4', five: '5', six: '6', seven: '7', eight: '8',
    nine: '9', colon: ':', semicolon: ';', less: '<', equal: '=', greater: '>',
    question: '?', at: '@', bracketleft: '[', backslash: '\\', bracketright: ']',
    asciicircum: '^', underscore: '_', grave: '`', braceleft: '{', bar: '|',
    braceright: '}', asciitilde: '~', quoteleft: '\u2018', quoteright: '\u2019',
    quotedblleft: '\u201c', quotedblright: '\u201d', endash: '\u2013', emdash: '\u2014',
    bullet: '\u2022', ellipsis: '\u2026', dagger: '\u2020', daggerdbl: '\u2021',
    trademark: '\u2122', copyright: '\u00a9', registered: '\u00ae', degree: '\u00b0',
    plusminus: '\u00b1', multiply: '\u00d7', divide: '\u00f7', fi: 'fi', fl: 'fl',
    ff: 'ff', ffi: 'ffi', ffl: 'ffl', section: '\u00a7', paragraph: '\u00b6',
    periodcentered: '\u00b7', germandbls: '\u00df', ae: '\u00e6', oe: '\u0153',
    oslash: '\u00f8', lslash: '\u0142', dotlessi: '\u0131', nbspace: ' '
  };

  function glyphToUnicode(name) {
    if (!name) return '';
    if (GLYPHS[name] !== undefined) return GLYPHS[name];
    var m = /^uni([0-9A-Fa-f]{4,6})$/.exec(name);
    if (m) { try { return String.fromCodePoint(parseInt(m[1], 16)); } catch (e) { return ''; } }
    m = /^u([0-9A-Fa-f]{4,6})$/.exec(name);
    if (m) { try { return String.fromCodePoint(parseInt(m[1], 16)); } catch (e) { return ''; } }
    if (name.length === 1) return name;
    // Accented names such as "eacute", "agrave".
    var ACC = { acute: '\u00b4', grave: '`', circumflex: '^', tilde: '~', dieresis: '\u00a8', ring: '\u02da', cedilla: '\u00b8', caron: '\u02c7' };
    m = /^([a-zA-Z])(acute|grave|circumflex|tilde|dieresis|ring|cedilla|caron)$/.exec(name);
    if (m) {
      var base = m[1];
      var comb = { acute: '\u0301', grave: '\u0300', circumflex: '\u0302', tilde: '\u0303', dieresis: '\u0308', ring: '\u030a', cedilla: '\u0327', caron: '\u030c' };
      try { return (base + comb[m[2]]).normalize('NFC'); } catch (e) { return base; }
    }
    return '';
  }

  function parseCMap(text) {
    var map = new Map();
    var re = /beginbfchar([\s\S]*?)endbfchar/g;
    var m;
    while ((m = re.exec(text))) {
      var body = m[1];
      var pairRe = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]*)>/g;
      var p;
      while ((p = pairRe.exec(body))) {
        map.set(parseInt(p[1], 16), hexToUtf16(p[2]));
      }
    }
    re = /beginbfrange([\s\S]*?)endbfrange/g;
    while ((m = re.exec(text))) {
      var rbody = m[1];
      var rangeRe = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(?:<([0-9A-Fa-f]+)>|\[([\s\S]*?)\])/g;
      var r;
      while ((r = rangeRe.exec(rbody))) {
        var lo = parseInt(r[1], 16);
        var hi = parseInt(r[2], 16);
        if (r[3] !== undefined) {
          var start = parseInt(r[3], 16);
          var span = Math.min(hi - lo, 65535);
          for (var i = 0; i <= span; i++) {
            map.set(lo + i, String.fromCharCode(start + i));
          }
        } else if (r[4] !== undefined) {
          var items = r[4].match(/<([0-9A-Fa-f]*)>/g) || [];
          items.forEach(function (h, idx) {
            map.set(lo + idx, hexToUtf16(h.replace(/[<>]/g, '')));
          });
        }
      }
    }
    return map;
  }

  function hexToUtf16(hex) {
    var clean = String(hex).replace(/[^0-9A-Fa-f]/g, '');
    if (clean.length % 4) clean = clean.padStart(Math.ceil(clean.length / 4) * 4, '0');
    var out = '';
    for (var i = 0; i < clean.length; i += 4) {
      out += String.fromCharCode(parseInt(clean.substr(i, 4), 16));
    }
    return out;
  }

  /* Legacy single-byte encodings. TextDecoder covers them natively in modern
     browsers and Node; the tables below are the fallback. */
  var decoderCache = {};

  function decoderFor(label) {
    if (decoderCache[label] !== undefined) return decoderCache[label];
    var d = null;
    try { d = new TextDecoder(label); } catch (e) { d = null; }
    decoderCache[label] = d;
    return d;
  }

  var MAC_ROMAN_HIGH =
    '\u00c4\u00c5\u00c7\u00c9\u00d1\u00d6\u00dc\u00e1\u00e0\u00e2\u00e4\u00e3\u00e5\u00e7\u00e9\u00e8' +
    '\u00ea\u00eb\u00ed\u00ec\u00ee\u00ef\u00f1\u00f3\u00f2\u00f4\u00f6\u00f5\u00fa\u00f9\u00fb\u00fc' +
    '\u2020\u00b0\u00a2\u00a3\u00a7\u2022\u00b6\u00df\u00ae\u00a9\u2122\u00b4\u00a8\u2260\u00c6\u00d8' +
    '\u221e\u00b1\u2264\u2265\u00a5\u00b5\u2202\u2211\u220f\u03c0\u222b\u00aa\u00ba\u03a9\u00e6\u00f8' +
    '\u00bf\u00a1\u00ac\u221a\u0192\u2248\u2206\u00ab\u00bb\u2026\u00a0\u00c0\u00c3\u00d5\u0152\u0153' +
    '\u2013\u2014\u201c\u201d\u2018\u2019\u00f7\u25ca\u00ff\u0178\u2044\u20ac\u2039\u203a\ufb01\ufb02' +
    '\u2021\u00b7\u201a\u201e\u2030\u00c2\u00ca\u00c1\u00cb\u00c8\u00cd\u00ce\u00cf\u00cc\u00d3\u00d4' +
    '\uf8ff\u00d2\u00da\u00db\u00d9\u0131\u02c6\u02dc\u00af\u02d8\u02d9\u02da\u00b8\u02dd\u02db\u02c7';

  function decodeByte(c, encoding) {
    if (encoding === 'WinAnsiEncoding') {
      var w = decoderFor('windows-1252');
      if (w) return w.decode(new Uint8Array([c]));
      return String.fromCharCode(c);
    }
    if (encoding === 'MacRomanEncoding') {
      if (c < 0x80) return String.fromCharCode(c);
      var m = decoderFor('macintosh');
      if (m) return m.decode(new Uint8Array([c]));
      return MAC_ROMAN_HIGH.charAt(c - 0x80) || String.fromCharCode(c);
    }
    return String.fromCharCode(c);
  }

  var LIGATURES = {
    '\ufb00': 'ff', '\ufb01': 'fi', '\ufb02': 'fl', '\ufb03': 'ffi',
    '\ufb04': 'ffl', '\ufb05': 'st', '\ufb06': 'st'
  };

  function normalizeLigatures(text) {
    return text.replace(/[\ufb00-\ufb06]/g, function (ch) { return LIGATURES[ch] || ch; });
  }

  function buildFonts(doc, resources) {
    var fonts = {};
    var res = doc.resolve(resources);
    if (!res || res.t !== 'dict') return fonts;
    var fontDict = doc.resolve(res.v.Font);
    if (!fontDict || fontDict.t !== 'dict') return fonts;
    Object.keys(fontDict.v).forEach(function (key) {
      var font = doc.resolve(fontDict.v[key]);
      if (!font || font.t !== 'dict') return;
      var subtype = doc.nameOf(font.v.Subtype);
      var info = { cmap: null, twoByte: subtype === 'Type0', differences: null, baseEncoding: doc.nameOf(font.v.Encoding) };
      if (font.v.ToUnicode && font.v.ToUnicode.t === 'ref') {
        var tu = doc.dict(font.v.ToUnicode.v);
        if (tu && tu.stream) info.cmap = tu;
      }
      var enc = doc.resolve(font.v.Encoding);
      if (enc && enc.t === 'dict') {
        var diffs = doc.resolve(enc.v.Differences);
        if (diffs && diffs.t === 'arr') {
          var code = 0;
          var table = {};
          diffs.v.forEach(function (item) {
            if (item.t === 'num') code = item.v;
            else if (item.t === 'name') { table[code] = glyphToUnicode(item.v); code++; }
          });
          info.differences = table;
        }
        var be = doc.nameOf(enc.v.BaseEncoding);
        if (be) info.baseEncoding = be;
      }

      // Glyph advance widths, used to place spaces when a PDF positions every
      // word with its own text matrix.
      var widthsNode = doc.resolve(font.v.Widths);
      if (widthsNode && widthsNode.t === 'arr') {
        var firstChar = font.v.FirstChar && font.v.FirstChar.t === 'num' ? font.v.FirstChar.v : 0;
        var wmap = {};
        widthsNode.v.forEach(function (w, idx) {
          var wd = doc.resolve(w);
          if (wd && wd.t === 'num') wmap[firstChar + idx] = wd.v;
        });
        info.widths = wmap;
      }
      var desc = doc.resolve(font.v.FontDescriptor);
      if (desc && desc.t === 'dict' && desc.v.MissingWidth && desc.v.MissingWidth.t === 'num') {
        info.defaultWidth = desc.v.MissingWidth.v;
      }

      fonts[key] = info;
    });
    return fonts;
  }

  /* ---------------- content stream text ---------------- */

  function decodeStringWithFont(str, font) {
    var out = '';
    if (!font) {
      for (var i = 0; i < str.length; i++) out += str[i];
      return out;
    }
    if (font.twoByte) {
      for (var j = 0; j + 1 < str.length; j += 2) {
        var code = (str.charCodeAt(j) << 8) | str.charCodeAt(j + 1);
        if (font.cmap && font.cmap.has(code)) out += font.cmap.get(code);
        else if (code >= 32 && code < 127) out += String.fromCharCode(code);
        else if (font.cmap && font.cmap.has(code & 0xff)) out += font.cmap.get(code & 0xff);
      }
      if (str.length % 2) {
        var last = str.charCodeAt(str.length - 1);
        if (font.cmap && font.cmap.has(last)) out += font.cmap.get(last);
      }
      return normalizeLigatures(out);
    }
    for (var k = 0; k < str.length; k++) {
      var c = str.charCodeAt(k) & 0xff;
      if (font.cmap && font.cmap.has(c)) { out += font.cmap.get(c); continue; }
      if (font.differences && font.differences[c] !== undefined) { out += font.differences[c]; continue; }
      out += decodeByte(c, font.baseEncoding);
    }
    return normalizeLigatures(out);
  }

  async function extractPageText(doc, page) {
    var contents = page.dict.v.Contents;
    var streams = [];
    var node = doc.resolve(contents);
    if (node && node.t === 'arr') {
      node.v.forEach(function (r) { var d = doc.resolve(r); if (d && d.stream) streams.push(d); });
    } else if (node && node.stream) {
      streams.push(node);
    }
    var chunks = [];
    for (var i = 0; i < streams.length; i++) chunks.push(await doc.streamText(streams[i]));
    var content = chunks.join('\n');

    var fonts = buildFonts(doc, page.resources);
    var fontData = {};
    var keys = Object.keys(fonts);
    for (var k = 0; k < keys.length; k++) {
      var f = fonts[keys[k]];
      var cmap = null;
      if (f.cmap) {
        try { cmap = parseCMap(await doc.streamText(f.cmap)); } catch (e) { cmap = null; }
      }
      fontData[keys[k]] = {
        cmap: cmap,
        twoByte: f.twoByte,
        differences: f.differences,
        baseEncoding: f.baseEncoding,
        widths: f.widths || null,
        defaultWidth: f.defaultWidth || 450
      };
    }

    var lines = [];
    var rules = [];
    var pendingRect = null;
    var buf = '';
    var bufSize = 0;
    var curY = 0;
    var curX = 0;
    var lineOriginX = 0;
    var lineOriginY = 0;
    var lineX = 0;
    var cells = [];
    var cell = null;
    var leading = 0;
    var fontSize = 12;
    var font = null;
    var tm = [1, 0, 0, 1, 0, 0];
    var tmScale = 1;
    var ctmScale = 1;
    /* Table borders are often drawn as stroked paths:
       "x1 y1 m x2 y2 l S". Track subpaths until the path is painted. */
    var pathPoint = null;
    var pathSegs = [];

    function effectiveSize() {
      return (fontSize || 12) * tmScale * ctmScale;
    }

    function resetPath() {
      pathPoint = null;
      pathSegs = [];
    }

    function strokeRules() {
      for (var pi = 0; pi < pathSegs.length; pi++) {
        var seg = pathSegs[pi];
        var dx = Math.abs(seg.x2 - seg.x1);
        var dy = Math.abs(seg.y2 - seg.y1);
        if (dx <= 0.5 && dy > 3) {
          rules.push({ x: seg.x1, y: Math.min(seg.y1, seg.y2), w: 0, h: dy });
        } else if (dy <= 0.5 && dx >= 8) {
          rules.push({ x: Math.min(seg.x1, seg.x2), y: seg.y1, w: dx, h: 0 });
        }
      }
    }

    function flush() {
      if (buf.trim()) {
        var lineEnd = curX;
        if (cells.length) {
          lineEnd = cells[0].end;
          for (var ci2 = 1; ci2 < cells.length; ci2++) lineEnd = Math.max(lineEnd, cells[ci2].end);
        }
        lines.push({
          text: buf.replace(/\s+$/, ''),
          size: bufSize || effectiveSize(),
          y: curY,
          x: cells.length ? cells[0].x : lineX,
          end: lineEnd,
          cells: cells.map(function (c) { return { x: c.x, end: c.end, text: c.text }; })
        });
      }
      buf = '';
      cells = [];
      cell = null;
    }

    function show(str) {
      var txt = decodeStringWithFont(str, font);
      if (!txt) return;
      var eff = effectiveSize();
      if (!buf) {
        bufSize = eff;
        lineX = curX;
      }
      /* A wide horizontal gap starts a new cell: this is how tables, aligned
         columns and TOC page numbers are recovered from the text stream. A
         large jump backwards means a new independently positioned chunk. */
      if (!cell || curX - cell.end > eff * 1.05 || curX < cell.x - eff * 0.5) {
        cell = { x: curX, end: curX, text: '' };
        cells.push(cell);
      }
      cell.text += txt;
      buf += txt;
      var w = 0;
      for (var ci = 0; ci < txt.length; ci++) {
        var code = txt.charCodeAt(ci);
        var gw = font && font.widths && font.widths[code] !== undefined ? font.widths[code] : (font && font.defaultWidth ? font.defaultWidth : 450);
        w += (gw / 1000) * eff;
      }
      curX += w;
      cell.end = curX;
    }

    var i2 = 0;
    var stack = [];
    var pending = [];
    var s = content;
    var guard = 0;

    while (i2 < s.length && guard++ < 4000000) {
      var c = s[i2];
      if (c === '(' || c === '<' && s[i2 + 1] !== '<' || c === '[' || c === '/' || c === '+' || c === '-' || c === '.' || (c >= '0' && c <= '9')) {
        var val = parseValue(s, i2);
        if (val.i <= i2) { i2++; continue; }
        pending.push(val);
        i2 = val.i;
        continue;
      }
      if (c === '%') { while (i2 < s.length && s[i2] !== '\n') i2++; continue; }
      if (isWs(c.charCodeAt(0))) { i2++; continue; }
      if (c === '<' && s[i2 + 1] === '<') {
        var dv = parseValue(s, i2);
        pending.push(dv);
        i2 = dv.i;
        continue;
      }
      if (c === ']' || c === ')' || c === '>') { i2++; continue; }

      var opStart = i2;
      while (i2 < s.length) {
        var oc = s.charCodeAt(i2);
        if (isWs(oc) || isDelim(oc)) break;
        i2++;
      }
      var op = s.slice(opStart, i2);
      if (!op) { i2++; continue; }

      if (op === 'BI') {
        var idIdx = s.indexOf('ID', i2);
        if (idIdx < 0) break;
        var eiIdx = s.indexOf('EI', idIdx + 2);
        i2 = eiIdx < 0 ? s.length : eiIdx + 2;
        pending = [];
        continue;
      }

      switch (op) {
        case 'm': {
          if (pending.length >= 2) {
            var mx = pending[pending.length - 2];
            var my = pending[pending.length - 1];
            if (mx && mx.t === 'num' && my && my.t === 'num') pathPoint = { x: mx.v, y: my.v };
          }
          break;
        }
        case 'l': {
          if (pending.length >= 2 && pathPoint) {
            var lx = pending[pending.length - 2];
            var ly = pending[pending.length - 1];
            if (lx && lx.t === 'num' && ly && ly.t === 'num') {
              pathSegs.push({ x1: pathPoint.x, y1: pathPoint.y, x2: lx.v, y2: ly.v });
              pathPoint = { x: lx.v, y: ly.v };
            }
          }
          break;
        }
        case 're': {
          if (pending.length >= 4) {
            var rr = pending.slice(pending.length - 4);
            if (rr.every(function (v) { return v && v.t === 'num'; })) {
              pendingRect = { x: rr[0].v, y: rr[1].v, w: rr[2].v, h: rr[3].v };
            }
          }
          break;
        }
        case 'f': case 'F': case 'f*':
        case 'S': case 's':
        case 'B': case 'B*': case 'b': case 'b*': {
          /* Stroked line segments (m/l/S) and thin filled/stroked rectangles
             are the table grid: Word and report generators draw borders one
             segment or one little rect at a time. */
          if (op !== 'f' && op !== 'F' && op !== 'f*') strokeRules();
          if (pendingRect && !pendingRect.clip) {
            var pr = pendingRect;
            var aw = Math.abs(pr.w);
            var ah = Math.abs(pr.h);
            if (aw <= 3 || ah <= 3) {
              var visible = aw >= 3 || ah >= 3;
              if (visible && aw > 0 && ah > 0) {
                rules.push({
                  x: pr.w < 0 ? pr.x + pr.w : pr.x,
                  y: pr.h < 0 ? pr.y + pr.h : pr.y,
                  w: aw,
                  h: ah
                });
              }
            }
          }
          resetPath();
          pendingRect = null;
          break;
        }
        case 'n':
          resetPath();
          pendingRect = null;
          break;
        case 'W': case 'W*':
          pendingRect = null;
          break;
        case 'BT':
          /* BT resets the text and line matrices: Td/Tm after it are relative
             to the page origin, not to the previous text run. */
          if (buf.trim()) flush();
          tm = [1, 0, 0, 1, 0, 0];
          tmScale = 1;
          lineOriginX = 0;
          lineOriginY = 0;
          curX = 0;
          curY = 0;
          break;
        case 'ET':
          break;
        case 'Tf': {
          var nameNode = pending[pending.length - 2];
          var sizeNode = pending[pending.length - 1];
          if (nameNode && nameNode.t === 'name') font = fontData[nameNode.v] || null;
          if (sizeNode && sizeNode.t === 'num') fontSize = sizeNode.v || fontSize;
          break;
        }
        case 'TL':
          if (pending.length && pending[pending.length - 1].t === 'num') leading = pending[pending.length - 1].v;
          break;
        case 'Td': {
          var tx = pending[pending.length - 2];
          var ty = pending[pending.length - 1];
          if (ty && ty.t === 'num' && ty.v !== 0) {
            if (buf.trim()) flush();
            lineOriginY += ty.v;
          }
          if (tx && tx.t === 'num') lineOriginX += tx.v;
          curX = lineOriginX;
          curY = lineOriginY;
          break;
        }
        case 'TD': {
          var tdx = pending[pending.length - 2];
          var tdy = pending[pending.length - 1];
          if (tdy && tdy.t === 'num') {
            leading = -tdy.v;
            if (tdy.v !== 0) {
              if (buf.trim()) flush();
              lineOriginY += tdy.v;
            }
          }
          if (tdx && tdx.t === 'num') lineOriginX += tdx.v;
          curX = lineOriginX;
          curY = lineOriginY;
          break;
        }
        case 'Tm': {
          if (pending.length >= 6) {
            var ta = pending[pending.length - 6];
            var tb = pending[pending.length - 5];
            var tc = pending[pending.length - 4];
            var td = pending[pending.length - 3];
            var e = pending[pending.length - 2];
            var f = pending[pending.length - 1];
            if (ta && ta.t === 'num' && td && td.t === 'num') {
              var tvb = tb && tb.t === 'num' ? tb.v : 0;
              var tvc = tc && tc.t === 'num' ? tc.v : 0;
              var s1 = Math.sqrt(ta.v * ta.v + tvb * tvb);
              var s2 = Math.sqrt(tvc * tvc + td.v * td.v);
              tmScale = Math.max(s1, s2) || 1;
            }
            var prevY = curY;
            var newY = f && f.t === 'num' ? f.v : prevY;
            if (f && f.t === 'num') {
              if (Math.abs(newY - prevY) > 0.5 && buf.trim()) flush();
              lineOriginY = newY;
            }
            if (e && e.t === 'num') {
              var newX = e.v;
              if (buf && !buf.endsWith(' ') && Math.abs(newY - prevY) <= 0.5) {
                var eff = effectiveSize();
                var gap = newX - curX;
                if (gap > eff * 0.22) {
                  buf += ' ';
                }
              }
              lineOriginX = newX;
            }
            curX = lineOriginX;
            curY = lineOriginY;
          }
          break;
        }
        case 'cm': {
          if (pending.length >= 6) {
            var ca = pending[pending.length - 6];
            var cb = pending[pending.length - 5];
            var cc = pending[pending.length - 4];
            var cd = pending[pending.length - 3];
            if (ca && ca.t === 'num' && cd && cd.t === 'num') {
              var cvb = cb && cb.t === 'num' ? cb.v : 0;
              var cvc = cc && cc.t === 'num' ? cc.v : 0;
              var cs1 = Math.sqrt(ca.v * ca.v + cvb * cvb);
              var cs2 = Math.sqrt(cvc * cvc + cd.v * cd.v);
              ctmScale = Math.max(cs1, cs2) || 1;
            }
          }
          break;
        }
        case 'T*':
          flush();
          lineOriginY -= leading || fontSize * 1.2;
          curX = lineOriginX;
          curY = lineOriginY;
          break;
        case 'Tj': {
          var t = pending[pending.length - 1];
          if (t && t.t === 'str') show(t.v);
          break;
        }
        case 'TJ': {
          var arr = pending[pending.length - 1];
          if (arr && arr.t === 'arr') {
            arr.v.forEach(function (item) {
              if (item.t === 'str') show(item.v);
              else if (item.t === 'num') {
                var adv = (-item.v / 1000) * effectiveSize();
                curX += adv;
                if (item.v < -120) {
                  if (buf && !/\s$/.test(buf)) buf += ' ';
                  if (cell && adv <= effectiveSize() * 1.05 && !/\s$/.test(cell.text)) cell.text += ' ';
                }
              }
            });
          }
          break;
        }
        case "'": {
          flush();
          lineOriginY -= leading || fontSize * 1.2;
          curX = lineOriginX;
          curY = lineOriginY;
          var ts = pending[pending.length - 1];
          if (ts && ts.t === 'str') show(ts.v);
          break;
        }
        case '"': {
          flush();
          lineOriginY -= leading || fontSize * 1.2;
          curX = lineOriginX;
          curY = lineOriginY;
          var tss = pending[pending.length - 1];
          if (tss && tss.t === 'str') show(tss.v);
          break;
        }
        default:
          break;
      }
      pending = [];
    }
    flush();
    lines.rules = rules;
    return lines;
  }

  /* ---------------- post-processing ---------------- */

  /* Group lines that share a baseline into rows and keep each line's
     horizontally separated chunks. This is the geometry that makes table
     reconstruction possible. */
  function buildRows(lines, leading, preserveOrder) {
    var tol = Math.max(1.5, leading * 0.45);
    var sorted = preserveOrder ? lines.slice() : lines.slice().sort(function (a, b) {
      if (Math.abs(a.y - b.y) > 0.6) return b.y - a.y;
      return (a.x || 0) - (b.x || 0);
    });
    var rows = [];
    sorted.forEach(function (line) {
      var last = rows[rows.length - 1];
      if (last && Math.abs(last.y - line.y) <= tol) last.lines.push(line);
      else rows.push({ y: line.y, lines: [line] });
    });
    rows.forEach(function (row) {
      row.lines.sort(function (a, b) { return (a.x || 0) - (b.x || 0); });
      row.cells = [];
      row.lines.forEach(function (l) {
        var cs = l.cells && l.cells.length ? l.cells : [{ x: l.x || 0, text: l.text }];
        cs.forEach(function (c) {
          var raw = String(c.text || '');
          var t = raw.replace(/\s+/g, ' ').trim();
          if (!t) return;
          row.cells.push({ x: c.x, end: c.end, y: l.y, text: t, lead: /^\s/.test(raw), trail: /\s$/.test(raw) });
        });
      });
      row.cells.sort(function (a, b) { return a.x - b.x; });
      row.toc = /(\.[\s.]*){3,}\s*(\d+|[ivxlcdm]+)\s*$/i.test(row.lines.map(function (l) { return l.text; }).join(' '));
    });
    return rows;
  }

  /* Glue the chunks of one table cell back together. PDF text normally has a
     real space glyph between words, so a chunk boundary with no whitespace on
     either side is a word split by justification or character tracking and
     must not gain a space. */
  function joinCell(parts) {
    var s = '';
    var prev = null;
    parts.forEach(function (p) {
      if (!s) {
        s = p.text;
      } else {
        /* Chunks on one line without whitespace are a word split by kerning;
           lines on different baselines are a wrapped cell and need a space. */
        var wrapped = prev && prev.y !== undefined && p.y !== undefined &&
                      Math.abs(prev.y - p.y) > 0.6;
        s += (prev && (prev.trail || p.lead || wrapped) ? ' ' : '') + p.text;
      }
      prev = p;
    });
    return s.replace(/\s+/g, ' ').trim();
  }

  /* Cluster near-identical coordinates into single averaged values. */
  function clusterEdges(values, tol) {
    var sorted = values.slice().sort(function (a, b) { return a - b; });
    var groups = [];
    sorted.forEach(function (v) {
      var g = groups[groups.length - 1];
      if (g && v - g.last <= tol) {
        g.sum += v;
        g.n++;
        g.last = v;
      } else {
        groups.push({ sum: v, n: 1, last: v });
      }
    });
    return groups.map(function (g) { return g.sum / g.n; });
  }

  function edgesMatch(a, b, tol) {
    if (a.length !== b.length) return false;
    for (var i = 0; i < a.length; i++) {
      if (Math.abs(a[i] - b[i]) > tol) return false;
    }
    return true;
  }

  /* Some report generators draw the outer border of a table only on the body
     or only on the header. Two row bands still belong to one table when one
     set of borders contains the other (up to two missing outer edges). */
  function edgesCompatible(a, b, tol) {
    if (edgesMatch(a, b, tol)) return true;
    var shortA = a.length <= b.length ? a : b;
    var longA = shortA === a ? b : a;
    if (longA.length - shortA.length > 2) return false;
    var j = 0;
    for (var i = 0; i < shortA.length; i++) {
      while (j < longA.length && longA[j] < shortA[i] - tol) j++;
      if (j >= longA.length || Math.abs(longA[j] - shortA[i]) > tol) return false;
      j++;
    }
    return true;
  }

  /* Many PDFs (anything printed from Word, ReportLab and friends) draw every
     table cell border. When those borders exist they give exact columns and
     rows, including wrapped and vertically merged cells, so use them before
     falling back to guessing a grid from text alignment. */
  function findRuledTables(rows, rules, leading) {
    rules = rules || [];
    var vs = [];
    var hs = [];
    rules.forEach(function (r) {
      if (r.w <= 3 && r.h > 3) {
        vs.push({ x: r.x + r.w / 2, top: r.y + r.h, bottom: r.y });
      } else if (r.h <= 3 && r.w >= 8) {
        hs.push({ y: r.y + r.h / 2, x1: r.x, x2: r.x + r.w });
      }
    });
    if (vs.length < 4 || !hs.length) return {};

    /* Vertical borders of one row overlap exactly; borders of neighbouring
       rows touch but do not overlap. */
    vs.sort(function (a, b) { return b.top - a.top; });
    var bands = [];
    vs.forEach(function (s) {
      var b = bands[bands.length - 1];
      var overlap = b ? Math.min(b.top, s.top) - Math.max(b.bottom, s.bottom) : -1;
      if (b && overlap > 0.3) {
        if (s.bottom < b.bottom) b.bottom = s.bottom;
        b.segs.push(s);
      } else {
        bands.push({ top: s.top, bottom: s.bottom, segs: [s] });
      }
    });
    bands = bands.filter(function (b) {
      b.edges = clusterEdges(b.segs.map(function (s) { return s.x; }), 2.5);
      return b.edges.length >= 2 && b.top - b.bottom >= 3;
    });
    if (!bands.length) return {};

    /* Adjacent bands with identical column edges are rows of the same table. */
    var regions = [];
    var cur = null;
    bands.forEach(function (b) {
      var prev = cur ? cur.bands[cur.bands.length - 1] : null;
      var adjacent = prev && prev.bottom - b.top <= 4 && prev.bottom - b.top >= -2;
      var same = adjacent && edgesCompatible(cur.edges, b.edges, 3.5);
      if (same) {
        cur.bands.push(b);
        if (b.bottom < cur.bottom) cur.bottom = b.bottom;
        if (b.top > cur.top) cur.top = b.top;
        /* Keep the most complete set of column borders. */
        if (b.edges.length > cur.edges.length) cur.edges = b.edges;
      } else {
        cur = { top: b.top, bottom: b.bottom, edges: b.edges, bands: [b] };
        regions.push(cur);
      }
    });

    var out = {};
    regions.forEach(function (reg) {
      var xs1 = reg.edges[0];
      var xs2 = reg.edges[reg.edges.length - 1];
      var ys = [];
      hs.forEach(function (h) {
        if (h.x2 < xs1 - 2 || h.x1 > xs2 + 2) return;
        if (h.y > reg.top + 1.6 || h.y < reg.bottom - 1.6) return;
        ys.push(h.y);
      });
      ys.sort(function (a, b) { return b - a; });
      var bounds = [];
      ys.forEach(function (y) {
        if (!bounds.length || bounds[bounds.length - 1] - y > 1.2) bounds.push(y);
      });

      var rowBands;
      if (bounds.length >= 2) {
        if (Math.abs(bounds[0] - reg.top) > 1.6) bounds.unshift(reg.top);
        if (Math.abs(bounds[bounds.length - 1] - reg.bottom) > 1.6) bounds.push(reg.bottom);
        rowBands = [];
        for (var i = 0; i + 1 < bounds.length; i++) {
          rowBands.push({ top: bounds[i], bottom: bounds[i + 1] });
        }
      } else {
        rowBands = reg.bands.slice();
      }
      if (rowBands.length < 2) return;

      var ncols = reg.edges.length - 1;
      var grid = rowBands.map(function () {
        var r = new Array(ncols);
        for (var c = 0; c < ncols; c++) r[c] = [];
        return r;
      });

      /* A vertical border is only drawn for the rows it really separates.
         Text that runs across a border that IS drawn means the "grid" is made
         of decorative lines (a brochure, not a table), so reject it. Merged
         cells have no border at that edge and are fine. */
      var segs = [];
      reg.bands.forEach(function (b) {
        b.segs.forEach(function (s) { segs.push(s); });
      });
      function hasBorder(edgeX, band) {
        for (var s = 0; s < segs.length; s++) {
          if (Math.abs(segs[s].x - edgeX) > 2.5) continue;
          if (Math.min(segs[s].top, band.top) - Math.max(segs[s].bottom, band.bottom) > 0.5) return true;
        }
        return false;
      }

      var chunkCount = 0;
      var badChunks = 0;
      var firstRow = -1;
      var lastRow = -1;
      rows.forEach(function (row, idx) {
        if (row.y > reg.top + 1.6 || row.y < reg.bottom - 1.6) return;
        if (firstRow < 0) firstRow = idx;
        lastRow = idx;
        var bi = -1;
        for (var b = 0; b < rowBands.length; b++) {
          if (row.y <= rowBands[b].top + 1.6 && row.y >= rowBands[b].bottom - 1.6) {
            bi = b;
            break;
          }
        }
        if (bi < 0) return;
        row.cells.forEach(function (c) {
          var ci = 0;
          for (var e = 0; e < ncols; e++) {
            if (c.x >= reg.edges[e] - 2) ci = e;
          }
          chunkCount++;
          if (typeof c.end === 'number' && c.end > c.x) {
            var crossed = 0;
            for (var e2 = 1; e2 < ncols; e2++) {
              if (c.x < reg.edges[e2] - 1 && c.end > reg.edges[e2] + 1 &&
                  hasBorder(reg.edges[e2], rowBands[bi])) {
                crossed++;
              }
            }
            /* Cell text may overflow its border by a few points, but text that
               runs across two or more drawn borders is prose squeezed into
               decorative lines, not a table cell. */
            if (crossed >= 2) badChunks++;
          }
          grid[bi][ci].push({ x: c.x, y: typeof c.y === 'number' ? c.y : row.y, text: c.text, lead: c.lead, trail: c.trail });
        });
      });

      if (chunkCount >= 4 && badChunks / chunkCount > 0.2) return;

      var outRows = grid.map(function (cellRow) {
        return cellRow.map(function (parts) {
          parts.sort(function (a, b) {
            if (Math.abs(a.y - b.y) > 0.6) return b.y - a.y;
            return a.x - b.x;
          });
          return joinCell(parts);
        });
      }).filter(function (r) {
        return r.some(function (v) { return !!v; });
      });

      if (firstRow < 0 || outRows.length < 2) return;
      out[firstRow] = { end: Math.max(firstRow, lastRow), rows: outRows };
    });

    return out;
  }

  /* Fallback for tables without drawn borders: turn a run of rows with
     aligned, horizontally separated chunks into a markdown table. Returns
     { end, rows } keyed by the first row index. */
  function findTableRegions(rows, median, leading, consumed) {
    var regions = {};
    var runs = [];
    var cur = null;

    rows.forEach(function (row, idx) {
      if (consumed && consumed[idx]) { cur = null; return; }
      if (row.cells.length < 2 || row.toc) return;
      if (cur) cur.y = rows[cur.last].y;
      if (cur && idx - cur.last <= 8 && Math.abs(cur.y - row.y) <= leading * 4.5) {
        cur.last = idx;
        cur.count++;
      } else {
        cur = { first: idx, last: idx, count: 1, y: row.y };
        runs.push(cur);
      }
    });

    runs.forEach(function (run) {
      if (run.count < 2) return;

      var range = rows.slice(run.first, run.last + 1);
      var endIdx = run.last;

      var xs = [];
      range.forEach(function (r) {
        r.cells.forEach(function (c) { xs.push(c.x); });
      });
      xs.sort(function (a, b) { return a - b; });
      var tol = 6;
      var cols = [];
      xs.forEach(function (x) {
        var last = cols[cols.length - 1];
        if (last && x - last.x <= tol) {
          last.sum += x;
          last.n++;
          last.x = last.sum / last.n;
        } else {
          cols.push({ x: x, sum: x, n: 1 });
        }
      });
      if (cols.length < 2) return;

      var out = [];

      range.forEach(function (row) {
        var arr = new Array(cols.length);
        for (var i = 0; i < cols.length; i++) arr[i] = [];
        row.cells.forEach(function (c) {
          var best = 0;
          var bestD = Infinity;
          for (var j = 0; j < cols.length; j++) {
            var d = Math.abs(c.x - cols[j].x);
            if (d < bestD) { bestD = d; best = j; }
          }
          if (bestD > tol * 2) return;
          arr[best].push(c);
        });
        arr = arr.map(joinCell);

        var filled = [];
        for (var k = 0; k < arr.length; k++) if (arr[k]) filled.push(k);

        /* A one-cell row is a wrapped cell, not a new row: glue it back to the
           same column. Look a few rows up so vertically merged cells (where
           another column's value sits between the wrapped lines) still join. */
        if (filled.length === 1) {
          var ci = filled[0];
          for (var b = out.length - 1; b >= 0 && b >= out.length - 6; b--) {
            if (Math.abs(out[b].y - row.y) > leading * 5) break;
            if (out[b].cells[ci]) {
              out[b].cells[ci] += ' ' + arr[ci];
              return;
            }
          }
        }
        out.push({ y: row.y, cells: arr });
      });

      var used = 0;
      var shared = 0;
      for (var c = 0; c < cols.length; c++) {
        var filledRows = 0;
        for (var r = 0; r < out.length; r++) if (out[r].cells[c]) filledRows++;
        if (filledRows) used++;
        if (filledRows >= 2) shared++;
      }
      if (out.length < 2 || used < 2) return;

      /* Real table columns are populated in most rows. Loose text that happens
         to line up in two rows (a title followed by a pricing line) does not
         share its columns, so require that. */
      if (out.length === 2 && shared / used < 0.8) return;
      if (out.length > 2 && shared / used < 0.4) return;

      if (out.some(function (r) {
        return r.cells.some(function (v) { return v.length > 800; });
      })) return;

      regions[run.first] = {
        end: endIdx,
        rows: out.map(function (r) { return r.cells; })
      };
    });

    return regions;
  }

  /* Multi-column pages: text streams often store one line from the left
     column, then one from the right column, at matching baselines. Grouping
     rows by baseline then interleaves the two articles. Detect a vertical
     gutter that no body line crosses and read each column top-to-bottom.
     Full-width lines (titles, pull quotes, footers) stay as anchors. */
  function columnLineEnd(line) {
    if (typeof line.end === 'number' && line.end > line.x) return line.end;
    var len = String(line.text || '').length;
    return (line.x || 0) + Math.max(len * (line.size || 12) * 0.42, (line.size || 12) * 1.5);
  }

  function findColumnGutter(items) {
    if (items.length < 8) return null;
    var intervals = items.map(function (l) {
      var x = l.x || 0;
      var end = columnLineEnd(l);
      return { line: l, x: x, end: Math.max(end, x + 1), y: l.y || 0 };
    });
    var minX = Infinity, maxX = -Infinity;
    intervals.forEach(function (it) { minX = Math.min(minX, it.x); maxX = Math.max(maxX, it.end); });
    if (!isFinite(minX) || maxX - minX < 40) return null;

    function scoreAt(c) {
      var left = [], right = [], crossing = 0;
      intervals.forEach(function (it) {
        if (it.end <= c + 0.5) left.push(it);
        else if (it.x >= c - 0.5) right.push(it);
        else crossing++;
      });
      if (left.length < 3 || right.length < 3) return null;
      if (crossing > Math.max(2, Math.floor(items.length * 0.18))) return null;
      var yl1 = Infinity, yl2 = -Infinity, yr1 = Infinity, yr2 = -Infinity;
      left.forEach(function (it) { yl1 = Math.min(yl1, it.y); yl2 = Math.max(yl2, it.y); });
      right.forEach(function (it) { yr1 = Math.min(yr1, it.y); yr2 = Math.max(yr2, it.y); });
      var overlap = Math.min(yl2, yr2) - Math.max(yl1, yr1);
      var spanL = Math.max(1, yl2 - yl1), spanR = Math.max(1, yr2 - yr1);
      if (overlap <= 0) return null;
      if (overlap < Math.min(spanL, spanR) * 0.35) return null;

      /* Columns contain wrapped prose, not just a handful of table cells. */
      var longL = 0, longR = 0;
      left.forEach(function (it) { if (String(it.line.text || '').trim().length >= 16) longL++; });
      right.forEach(function (it) { if (String(it.line.text || '').trim().length >= 16) longR++; });
      var proseL = longL / left.length, proseR = longR / right.length;
      if (proseL < 0.45 && proseR < 0.45) return null;
      return Math.min(left.length, right.length) + Math.min(proseL, proseR) * 4 - crossing * 2;
    }

    /* Try candidate gutters between sorted x endpoints plus a coarse sweep. */
    var candidates = [];
    intervals.forEach(function (it) { candidates.push(it.x, it.end); });
    candidates.sort(function (a, b) { return a - b; });
    var cPoints = [];
    for (var i = 1; i < candidates.length; i++) {
      if (candidates[i] - candidates[i - 1] > 4) cPoints.push((candidates[i] + candidates[i - 1]) / 2);
    }
    var steps = 48;
    for (var s = 1; s < steps; s++) cPoints.push(minX + (maxX - minX) * s / steps);
    var best = null;
    cPoints.forEach(function (c) {
      var score = scoreAt(c);
      if (score != null && (best == null || score > best.score)) best = { c: c, score: score };
    });
    return best ? best.c : null;
  }

  function orderColumnLines(lines, depth) {
    depth = depth || 0;
    if (!lines || lines.length < 6 || depth > 3) return null;
    var gutter = findColumnGutter(lines);
    if (gutter == null) return null;

    function sortByY(a, b) {
      if (Math.abs((a.y || 0) - (b.y || 0)) > 0.6) return (b.y || 0) - (a.y || 0);
      return (a.x || 0) - (b.x || 0);
    }
    var sorted = lines.slice().sort(sortByY);
    var out = [];
    var bucket = [];
    function emitBucket() {
      if (!bucket.length) return;
      var left = [], right = [];
      bucket.forEach(function (l) {
        var center = ((l.x || 0) + columnLineEnd(l)) / 2;
        if (center < gutter) left.push(l);
        else right.push(l);
      });
      if (left.length >= 3 && right.length >= 3) {
        var leftOrdered = orderColumnLines(left, depth + 1) || left.slice().sort(sortByY);
        var rightOrdered = orderColumnLines(right, depth + 1) || right.slice().sort(sortByY);
        Array.prototype.push.apply(out, leftOrdered);
        Array.prototype.push.apply(out, rightOrdered);
      } else {
        Array.prototype.push.apply(out, bucket.slice().sort(sortByY));
      }
      bucket = [];
    }
    sorted.forEach(function (l) {
      var x = l.x || 0;
      var end = columnLineEnd(l);
      var crosses = x < gutter - 0.5 && end > gutter + 0.5;
      if (crosses) {
        emitBucket();
        out.push(l);
      } else {
        bucket.push(l);
      }
    });
    emitBucket();
    return out;
  }

  function linesToMarkdown(lines) {
    if (!lines.length) return '';
    var freq = {};
    var sizes = [];
    lines.forEach(function (l) {
      var key = Math.round(l.size * 2) / 2;
      freq[key] = (freq[key] || 0) + 1;
      sizes.push(key);
    });
    var bodySize = 12;
    var best = -1;
    Object.keys(freq).forEach(function (k) {
      if (freq[k] > best) { best = freq[k]; bodySize = parseFloat(k); }
    });
    sizes.sort(function (a, b) { return a - b; });
    var median = sizes[Math.floor(sizes.length / 2)] || bodySize;

    /* Reorder multi-column pages before paragraph/table detection. */
    var orderedLines = orderColumnLines(lines, 0);
    var columnsReordered = false;
    if (orderedLines && orderedLines.length === lines.length) {
      orderedLines.rules = lines.rules;
      lines = orderedLines;
      columnsReordered = true;
    }

    var blocks = [];
    var para = '';
    var prev = null;
    var lastListIndex = -1;

    /* Learn the dominant line spacing of this page: body text uses it, paragraph
       gaps are larger. This keeps double-spaced PDFs from turning into one
       paragraph per line. */
    var gapFreq = {};
    for (var gi = 1; gi < lines.length; gi++) {
      var g = Math.abs(lines[gi - 1].y - lines[gi].y);
      if (g > 0 && g < median * 4) {
        var gk = Math.round(g * 2) / 2;
        gapFreq[gk] = (gapFreq[gk] || 0) + 1;
      }
    }
    var leading = median * 1.2;
    var bestGap = 0;
    Object.keys(gapFreq).forEach(function (k) {
      if (gapFreq[k] > bestGap) { bestGap = gapFreq[k]; leading = parseFloat(k); }
    });

    function flushPara() {
      if (para.trim()) blocks.push(U.mdParagraph(para));
      para = '';
      lastListIndex = -1;
    }

    var rows = buildRows(lines, leading, columnsReordered);
    var tableRegions = findRuledTables(rows, lines.rules, leading);

    /* Rows consumed by a real ruled table must not be guessed at again. */
    var consumed = new Array(rows.length);
    Object.keys(tableRegions).forEach(function (k) {
      for (var i = Number(k); i <= tableRegions[k].end; i++) consumed[i] = true;
    });
    var guessed = findTableRegions(rows, median, leading, consumed);
    Object.keys(guessed).forEach(function (k) { tableRegions[k] = guessed[k]; });

    function processLine(line) {
      var text = line.text.replace(/\s+/g, ' ').trim();
      if (!text) return;
      var size = Math.round(line.size * 2) / 2;

      var headingLevel = 0;
      if (/^(table of contents|contents|overview|abstract|executive summary|index)$/i.test(text)) headingLevel = 2;
      else if (size >= median * 1.7 && text.length < 140) headingLevel = 1;
      else if (size >= median * 1.32 && text.length < 160) headingLevel = 2;
      else if (size >= median * 1.12 && text.length < 200 && !/[.;:,]$/.test(text)) headingLevel = 3;

      if (headingLevel) {
        flushPara();
        blocks.push(U.mdHeading(text, headingLevel));
        prev = null;
        return;
      }

      var isToc = /(\.[\s.]*){3,}\s*(\d+|[ivxlcdm]+)\s*$/i.test(text);
      if (isToc) {
        flushPara();
        var clean = text.replace(/\s*(\.[\s.]*){3,}\s*(\d+|[ivxlcdm]+)\s*$/i, ' ... $2');
        var sm = /^(\d+(?:\.\d+)*)\.?\s+(.*)$/.exec(clean);
        if (sm) {
          var sec = sm[1];
          var rest = sm[2];
          var depth = (sec.match(/\./g) || []).length;
          var indent = '  '.repeat(depth);
          blocks.push(indent + '- ' + sec + '. ' + rest);
        } else {
          blocks.push('- ' + clean);
        }
        prev = null;
        return;
      }

      var secNum = /^(\d{1,3}(?:\.\d{1,3})+)\.?\s+(.*)$/.exec(text);
      if (secNum && text.length < 120 && !/[;:,]$/.test(text)) {
        flushPara();
        var secDepth = (secNum[1].match(/\./g) || []).length;
        var lvl = Math.min(6, Math.max(2, secDepth + 1));
        blocks.push(U.mdHeading(text, lvl));
        prev = null;
        return;
      }

      var bullet = /^([\u2022\u25cf\u25aa\u25e6\u00b7\u2013\u2014\-*]|\d{1,3}[.)])\s+/.exec(text);
      if (bullet) {
        flushPara();
        blocks.push(/^\d{1,3}[.)]/.test(text) ? text.replace(/^(\d{1,3})[.)]\s+/, '$1. ') : '- ' + text.replace(/^([\u2022\u25cf\u25aa\u25e6\u00b7\u2013\u2014\-*])\s+/, ''));
        lastListIndex = blocks.length - 1;
        prev = line;
        return;
      }

      if (!para) {
        /* A list item whose text wraps: glue the wrapped line back on. */
        if (lastListIndex >= 0 && blocks[lastListIndex] &&
            Math.abs((prev ? prev.y : line.y) - line.y) <= leading * 1.3) {
          blocks[lastListIndex] += ' ' + text;
          prev = line;
          return;
        }
        para = text;
        prev = line;
        return;
      }

      var gap = Math.abs((prev ? prev.y : line.y) - line.y);
      var endsSentence = /[.!?:;]$/.test(para);
      var startsUpper = /^[A-Z0-9(\u2022\u201c"']/.test(text);

      // Same paragraph when the line follows at (or near) the document's own
      // leading. A sentence end plus a capitalised next line and extra space is
      // a paragraph break; anything wider than ~1.5 leadings is one too.
      var joinable;
      if (gap <= leading * 1.15) joinable = true;
      else if (gap <= leading * 1.6) joinable = !(endsSentence && startsUpper);
      else joinable = false;
      if (joinable && para.length <= 12 && endsSentence) joinable = false;

      if (joinable) para += ' ' + text;
      else { flushPara(); para = text; }
      prev = line;
    }

    for (var ri = 0; ri < rows.length; ri++) {
      var region = tableRegions[ri];
      if (region) {
        flushPara();
        blocks.push(U.mdTable(region.rows));
        prev = null;
        ri = region.end;
        continue;
      }
      for (var li = 0; li < rows[ri].lines.length; li++) processLine(rows[ri].lines[li]);
    }
    flushPara();

    var md = '';
    for (var bi = 0; bi < blocks.length; bi++) {
      var b = blocks[bi];
      if (!md) {
        md = b;
      } else {
        var prevIsList = /^\s*[-*]\s+/.test(blocks[bi - 1]);
        var curIsList = /^\s*[-*]\s+/.test(b);
        if (prevIsList && curIsList) {
          md += '\n' + b;
        } else {
          md += '\n\n' + b;
        }
      }
    }
    // Re-join words broken across lines with a hyphen.
    md = md.replace(/([a-z])-\n([a-z])/g, '$1$2');
    return U.collapseBlankLines(md);
  }

  async function convert(bytes, opts) {
    opts = opts || {};
    var ocrLang = opts.ocrLang || (D2A.ocr && D2A.ocr.language) || 'eng';
    var doc = new PdfDoc(bytes);
    doc.scan();
    await doc.expandObjectStreams();

    var encrypted = /\/Encrypt\s/.test(doc.s.slice(-200000)) || /\/Encrypt\s*\d+\s+\d+\s+R/.test(doc.s);
    var pages = doc.pages();
    var warnings = [];
    if (encrypted) warnings.push('This PDF appears to be encrypted; extracted text may be incomplete or missing.');

    var sections = [];
    var textPages = 0;
    var ocrPages = 0;
    var ocrSkipped = 0;
    var imageOcrCount = 0;
    var ocrError = '';
    var allText = '';
    var maxPages = opts.maxPages || 400;
    /* By default every scanned page is OCR'd. Callers can still pass a
       positive maxOcrPages to cap long jobs. */
    var maxOcrPages = typeof opts.maxOcrPages === 'number' ? opts.maxOcrPages : 0;
    var cappedOcr = maxOcrPages > 0;
    var multiPage = pages.length > 1;
    var ocr = D2A.ocr;
    var canOcr = opts.ocr !== false && ocr && typeof ocr.recognize === 'function' && typeof document !== 'undefined';

    for (var i = 0; i < pages.length && i < maxPages; i++) {
      var lines = [];
      try {
        lines = await extractPageText(doc, pages[i]);
      } catch (e) {
        lines = [];
      }
      var md = linesToMarkdown(lines);
      var pageText = md.trim();
      /* A page with real selectable text is done. A page with no text (or
         only a stray page number/header) is treated as scanned. */
      if (pageText.length >= 12) {
        var textPageMd = md;
        if (opts.ocrImages && canOcr && !ocrError) {
          try {
            var pageImgs = await extractPageImages(doc, pages[i]);
            var parts = [];
            var topImgs = pageImgs.slice(0, 2);
            for (var pi = 0; pi < topImgs.length; pi++) {
              var pimg = topImgs[pi];
              if (typeof opts.onProgress === 'function') {
                opts.onProgress({ status: 'OCR image ' + (pi + 1) + '/' + topImgs.length + ' on page ' + (i + 1), progress: 0 });
              }
              var pres = await ocr.recognize(pimg.bytes, pimg.name, { lang: ocrLang });
              var ptxt = resultText(pres);
              if (ptxt && ptxt.trim()) {
                parts.push(ptxt.trim());
                imageOcrCount++;
              }
            }
            if (parts.length) {
              textPageMd = md + '\n\n#### Embedded image OCR\n\n' + parts.join('\n\n');
            }
          } catch (e) { /* OCR of decorative images on a text page is best-effort */ }
        }
        textPages++;
        allText += textPageMd + '\n\n';
        sections.push(multiPage ? '### Page ' + (i + 1) + '\n\n' + textPageMd : textPageMd);
        continue;
      }

      /* Scanned page: OCR its embedded images. */
      var usedOcr = false;
      var ocrMarkdown = '';
      if (canOcr && !ocrError && (!cappedOcr || ocrPages < maxOcrPages)) {
        try {
          var images = await extractPageImages(doc, pages[i]);
          if (images.length) {
            var largest = images[0].area;
            var chosen = images.filter(function (im, idx) {
              return idx === 0 || (im.area >= largest * 0.35 && idx < 4);
            });
            for (var ii = 0; ii < chosen.length; ii++) {
              var img = chosen[ii];
              if (typeof opts.onProgress === 'function') {
                opts.onProgress({ status: 'OCR page ' + (i + 1) + '/' + pages.length, progress: 0 });
              }
              var ores = await ocr.recognize(img.bytes, img.name, {
                lang: ocrLang,
                onProgress: (function (pageNo) {
                  return function (p) {
                    if (typeof opts.onProgress === 'function' && p) {
                      opts.onProgress({ status: 'OCR page ' + pageNo + '/' + pages.length + ': ' + p.status, progress: p.progress });
                    }
                  };
                })(i + 1)
              });
              var piece = resultText(ores);
              if (piece && piece.trim()) ocrMarkdown += (ocrMarkdown ? '\n\n' : '') + piece.trim();
            }
          }
        } catch (e) {
          ocrError = e && e.message ? e.message : String(e);
        }
        if (ocrMarkdown.trim()) {
          usedOcr = true;
          ocrPages++;
          var combinedText = pageText && ocrMarkdown.indexOf(pageText) < 0 ? pageText + '\n\n' + ocrMarkdown : ocrMarkdown;
          var cleanOcr = U.collapseBlankLines(combinedText);
          allText += cleanOcr + '\n\n';
          sections.push(multiPage ? '### Page ' + (i + 1) + '\n\n' + cleanOcr : cleanOcr);
        }
      } else if (canOcr && !ocrError && cappedOcr && ocrPages >= maxOcrPages) {
        ocrSkipped++;
      }

      if (!usedOcr && pageText) {
        textPages++;
        allText += md + '\n\n';
        sections.push(multiPage ? '### Page ' + (i + 1) + '\n\n' + md : md);
      }
    }

    if (!pages.length) {
      warnings.push('No pages could be located in this PDF. It may be damaged or use an unusual structure.');
    }
    if (ocrPages) {
      var langLabel = ocr && typeof ocr.languageName === 'function' ? ocr.languageName(ocrLang) : ocrLang;
      warnings.push('Scanned page(s) were read with OCR (' + langLabel + '). Recognition is approximate — verify numbers, names and symbols.');
      if (ocrSkipped) warnings.push('OCR was limited to the first ' + maxOcrPages + ' scanned pages (' + ocrSkipped + ' more page(s) had no text layer).');
    }
    if (imageOcrCount) {
      var imgLangLabel = ocr && typeof ocr.languageName === 'function' ? ocr.languageName(ocrLang) : ocrLang;
      warnings.push(imageOcrCount + ' embedded image(s) on text pages were read with OCR (' + imgLangLabel + '). Recognition is approximate — verify numbers, names and symbols.');
    }
    if (pages.length && !textPages && !ocrPages) {
      if (ocrError) {
        warnings.push('No selectable text was found, and OCR fallback could not run: ' + ocrError + '.');
      } else if (canOcr && opts.ocr !== false) {
        warnings.push('No selectable text was found. OCR ran on the scanned pages but found no readable text (they may be blank, blurry or use an unsupported image encoding).');
      } else {
        warnings.push('No selectable text was found. This looks like a scanned/image PDF, which needs OCR — the text layer does not exist.');
      }
    }
    if (pages.length > maxPages) warnings.push('Only the first ' + maxPages + ' pages were processed.');
    if (encrypted && !textPages && !ocrPages) warnings.push('Encrypted PDFs cannot be read without the password.');

    var markdown = (textPages || ocrPages) ? U.collapseBlankLines(sections.join('\n\n')) : '_(No extractable text in this PDF. It is most likely a scanned document that requires OCR.)_';

    var docTitle = '';
    var h1 = markdown.match(/^#\s+(.+)$/m);
    if (h1) docTitle = h1[1].trim();

    return {
      kind: 'pdf',
      title: docTitle,
      markdown: markdown,
      ai_ready: (textPages || ocrPages) ? true : false,
      meta: {
        pages: pages.length,
        pagesWithText: textPages,
        pagesOcr: ocrPages,
        ocr: ocrPages > 0,
        imagesOcr: imageOcrCount || undefined,
        ocrLanguage: (ocrPages > 0 || imageOcrCount > 0) ? ocrLang : undefined,
        encrypted: encrypted
      },
      warnings: warnings
    };
  }

  function resultText(result) {
    if (!result) return '';
    return typeof result.markdown === 'string' ? result.markdown : (result.text || '');
  }

  D2A.converters = D2A.converters || {};
  D2A.converters.pdf = convert;
  D2A.pdf = {
    PdfDoc: PdfDoc,
    parseCMap: parseCMap,
    extractPageText: extractPageText,
    linesToMarkdown: linesToMarkdown,
    buildRows: buildRows,
    findTableRegions: findTableRegions,
    findRuledTables: findRuledTables,
    extractPageImages: extractPageImages,
    decodeCcittFax: decodeCcittFax,
    encodePng: encodePng
  };
})(typeof globalThis !== 'undefined' ? globalThis : this);
