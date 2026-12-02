// Creo Fixture Builder: the zip, made in the page (builders/gen/creo_pack.js, put into build_creo.html by
// builders/gen/emit_creo.py). No PowerShell, no terminal, no other program: locked-down PCs block those.
// It takes each built design's newest save (p01a.prt.3 goes in as p01a.prt) and its STEP copy (as p01a.step), plus
// results.json and FixtureBuilder.log. Every file is scanned, raw and inside its compressed streams, for a folder
// or name that points at a person: a design whose file has one is marked failed in the zipped results.json and left
// out. The text files go in with those replaced (%USERPROFILE% ...). The same rules as creo_privacy.ps1.
var CreoPack = (function () {
  'use strict';
  var COMMON = ['admin', 'administrator', 'user', 'users', 'owner', 'public', 'shared', 'guest', 'default', 'test', 'home',
                'work', 'data', 'local', 'system', 'dev', 'cad', 'creo', 'ptc', 'pc', 'workgroup', 'azuread', 'domain'];
  var TAIL = '(?:[^"\'<>|\\r\\n\\\\]|\\\\(?!"))*';
  var PROFILE = '(?:[A-Za-z]:)?[\\\\/]+(Users|Documents and Settings)[\\\\/]+(?!(Public|Default|All Users|Shared)([\\\\/"]|$))[^\\\\/"<>|:*?\\x00\\r\\n]{2,64}';
  var HOME = '/(home|Users)/(?!(Shared|Public)(/|$))[^/\\x00"<>|\\r\\n]{1,64}';
  var UNC = '\\\\\\\\[A-Za-z0-9._-]{2,}\\\\';
  var PERSONAL = new RegExp(PROFILE + '|OneDrive|' + HOME + '|' + UNC, 'i');

  function escape(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
  // A word that names someone (user, profile folder, PC, domain, logon server), as a pattern: letters and digits
  // around it do not count (D:\ray-work is a hit, array is not). Too short or a common word: none.
  function wordPattern(word) {
    var w = String(word || '').replace(/^[\\\/ ]+|[\\\/ ]+$/g, '');
    if (w.length < 3 || COMMON.indexOf(w.toLowerCase()) >= 0) return null;
    return '(?<![\\p{L}\\p{N}])' + escape(w) + '(?![\\p{L}\\p{N}])';
  }

  // who: {USERNAME, USERPROFILE, COMPUTERNAME, USERDOMAIN, LOGONSERVER, OneDrive, ...} as far as Creo told us.
  function Privacy(who) {
    who = who || {};
    var folders = ['USERPROFILE', 'OneDrive', 'OneDriveCommercial', 'OneDriveConsumer', 'HOMESHARE']
      .map(function (k) { return who[k]; })
      .filter(function (f) { return f && f.length >= 4 && !/^[A-Za-z]:[\\\/]+Users[\\\/]+Public([\\\/]|$)/i.test(f); })
      .map(function (f) { return f.replace(/[\\\/]+$/, ''); })
      .sort(function (a, b) { return b.length - a.length; });
    var secrets = folders.slice();
    if (who.USERNAME && who.USERNAME.length >= 2) secrets.push('\\' + who.USERNAME + '\\', '/' + who.USERNAME + '/');
    var leaf = who.USERPROFILE ? who.USERPROFILE.replace(/[\\\/]+$/, '').split(/[\\\/]/).pop() : '';
    var words = [];
    [[who.USERNAME, '%USERNAME%'], [leaf, '%USERNAME%'], [who.COMPUTERNAME, '%COMPUTERNAME%'], [who.USERDOMAIN, '%USERDOMAIN%'],
     [who.LOGONSERVER, '%LOGONSERVER%']].forEach(function (pair) {
      var p = wordPattern(pair[0]);
      if (p && !words.some(function (w) { return w[0] === p; })) words.push([p, pair[1]]);
    });
    this.folders = folders;
    this.secrets = secrets.map(function (s) { return s.toLowerCase(); });
    this.words = words.map(function (w) { return [new RegExp(w[0], 'iu'), new RegExp(w[0], 'giu'), w[1]]; });
  }
  Privacy.prototype.personal = function (path) {
    if (!path) return false;
    var low = String(path).toLowerCase();
    if (this.folders.some(function (f) { return low.indexOf(f.toLowerCase()) === 0; })) return true;
    return this.hitText(String(path) + '\\');
  };
  // Text with the person taken out: a personal path goes WHOLE, with the rest of it, up to a quote or the end of
  // the line (C:\Users\bob\Dropbox (Acme Corp)\x leaves nothing of Acme); then the words.
  Privacy.prototype.scrub = function (text) {
    if (text === null || text === undefined) return text;
    var s = String(text);
    this.folders.forEach(function (folder) {
      [folder, folder.replace(/\\/g, '\\\\'), folder.replace(/\\/g, '/')].forEach(function (form) {
        s = s.replace(new RegExp(escape(form) + TAIL, 'gi'), '%USERPROFILE%');
      });
    });
    s = s.replace(new RegExp(PROFILE + TAIL, 'gi'), '%USERPROFILE%')
         .replace(new RegExp(HOME + TAIL, 'g'), '/%USERPROFILE%')
         .replace(new RegExp('OneDrive' + TAIL, 'gi'), '%OneDrive%')
         .replace(new RegExp('\\\\\\\\+[A-Za-z0-9._$-]{2,}[\\\\/]' + TAIL, 'g'), '%SHARE%');
    this.words.forEach(function (w) { s = s.replace(w[1], w[2]); });
    return s;
  };
  Privacy.prototype.hitText = function (text) {
    var low = text.toLowerCase();
    if (this.secrets.some(function (s) { return low.indexOf(s) >= 0; })) return true;
    if (this.words.some(function (w) { return w[0].test(text); })) return true;
    return PERSONAL.test(text);
  };
  // Bytes read every way a name can be stored: Latin-1, UTF-8, and UTF-16 at both byte alignments (a path at an
  // odd offset is missed by an even-only read).
  Privacy.prototype.hitBytes = function (bytes) {
    if (bytes.length < 2) return false;
    if (this.hitText(latin1(bytes)) || this.hitText(utf8(bytes))) return true;
    return this.hitText(utf16(bytes, 0)) || this.hitText(utf16(bytes, 1));
  };
  // True when the bytes, or any compressed stream inside them, name the person. Fails closed: a stream that cannot
  // be scanned to its end (over 64 MB) counts as a hit.
  Privacy.prototype.leaks = function (bytes) {
    try { return this.scan(bytes); } catch (e) { return true; }
  };
  Privacy.prototype.scan = function (bytes) {
    if (this.hitBytes(bytes)) return true;
    var self = this;
    return [0x78, 0x1F, 0x50].some(function (marker) {
      for (var i = bytes.indexOf(marker); i >= 0 && i < bytes.length - 30; i = bytes.indexOf(marker, i + 1)) {
        var at = streamStart(bytes, i);
        if (at > 0 && at < bytes.length) {
          var inner = inflate(bytes, at);
          if (inner && self.hitBytes(inner)) return true;
        }
      }
      return false;
    });
  };

  function latin1(bytes) {
    var out = '';
    for (var i = 0; i < bytes.length; i += 8192) out += String.fromCharCode.apply(null, bytes.subarray(i, i + 8192));
    return out;
  }
  function utf8(bytes) { return new TextDecoder('utf-8').decode(bytes); }
  function utf16(bytes, from) {
    var n = (bytes.length - from) >> 1, out = '';
    for (var i = 0; i < n; i += 8192) {
      var codes = [];
      for (var j = i; j < Math.min(n, i + 8192); j++) codes.push(bytes[from + 2 * j] | (bytes[from + 2 * j + 1] << 8));
      out += String.fromCharCode.apply(null, codes);
    }
    return out;
  }

  // Where the deflate data of a zlib (78 xx), gzip (1F 8B 08) or zip entry (PK 03 04, method 8) header at i starts.
  function streamStart(b, i) {
    if (b[i] === 0x78 && ((b[i] * 256 + b[i + 1]) % 31) === 0 && (b[i + 1] & 0x20) === 0) return i + 2;
    if (b[i] === 0x1F && b[i + 1] === 0x8B && b[i + 2] === 8) return i + 10;
    if (b[i] === 0x50 && b[i + 1] === 0x4B && b[i + 2] === 3 && b[i + 3] === 4 && b[i + 8] === 8) {
      return i + 30 + b[i + 26] + 256 * b[i + 27] + b[i + 28] + 256 * b[i + 29];
    }
    return -1;
  }

  // Raw deflate (RFC 1951), our own small decoder. Returns the inflated bytes, or null when the data at `at` is not
  // a valid stream or inflates to under 16 bytes. Over 64 MB it throws: leaks() counts that as a hit.
  var LIMIT = 64 * 1024 * 1024;
  var LBASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
  var LEXT = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
  var DBASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073,
               4097, 6145, 8193, 12289, 16385, 24577];
  var DEXT = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
  var ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];
  function Bad() { }
  function huffman(lengths) {
    var counts = new Uint16Array(16), offs = new Uint16Array(16), symbols = new Uint16Array(lengths.length);
    for (var i = 0; i < lengths.length; i++) counts[lengths[i]]++;
    counts[0] = 0;
    for (i = 1; i < 16; i++) offs[i] = offs[i - 1] + counts[i - 1];
    for (i = 0; i < lengths.length; i++) if (lengths[i]) symbols[offs[lengths[i]]++] = i;
    return { counts: counts, symbols: symbols };
  }
  var FIXED_L, FIXED_D;
  function inflate(src, at) {
    var pos = at, bit = 0, bits = 0;
    var out = new Uint8Array(65536), len = 0;
    function need(n) {
      while (bits < n) {
        if (pos >= src.length) throw new Bad();
        bit |= src[pos++] << bits; bits += 8;
      }
    }
    function take(n) { need(n); var v = bit & ((1 << n) - 1); bit >>>= n; bits -= n; return v; }
    function decode(h) {
      var code = 0, first = 0, index = 0;
      for (var l = 1; l < 16; l++) {
        code |= take(1);
        var count = h.counts[l];
        if (code - count < first) return h.symbols[index + (code - first)];
        index += count; first += count; first <<= 1; code <<= 1;
      }
      throw new Bad();
    }
    function put(b) {
      if (len === out.length) {
        if (out.length >= LIMIT) throw new Error('a compressed stream is over 64 MB: not scanned to its end');
        var bigger = new Uint8Array(Math.min(out.length * 2, LIMIT)); bigger.set(out); out = bigger;
      }
      out[len++] = b;
    }
    try {
      var last;
      do {
        last = take(1);
        var type = take(2);
        if (type === 0) {
          bit = 0; bits = 0;
          if (pos + 4 > src.length) throw new Bad();
          var n = src[pos] | (src[pos + 1] << 8), nn = src[pos + 2] | (src[pos + 3] << 8);
          if ((n ^ 0xFFFF) !== nn) throw new Bad();
          pos += 4;
          if (pos + n > src.length) throw new Bad();
          for (var k = 0; k < n; k++) put(src[pos++]);
          continue;
        }
        var lit, dist;
        if (type === 1) {
          if (!FIXED_L) {
            var fl = new Uint8Array(288);
            for (k = 0; k < 288; k++) fl[k] = k < 144 ? 8 : k < 256 ? 9 : k < 280 ? 7 : 8;
            FIXED_L = huffman(fl);
            var fd = new Uint8Array(30); fd.fill(5); FIXED_D = huffman(fd);
          }
          lit = FIXED_L; dist = FIXED_D;
        } else if (type === 2) {
          var hlit = take(5) + 257, hdist = take(5) + 1, hclen = take(4) + 4;
          if (hlit > 286 || hdist > 30) throw new Bad();
          var cl = new Uint8Array(19);
          for (k = 0; k < hclen; k++) cl[ORDER[k]] = take(3);
          var ch = huffman(cl), lengths = new Uint8Array(hlit + hdist);
          for (k = 0; k < hlit + hdist;) {
            var sym = decode(ch);
            if (sym < 16) { lengths[k++] = sym; continue; }
            var rep, val = 0;
            if (sym === 16) { if (!k) throw new Bad(); val = lengths[k - 1]; rep = 3 + take(2); }
            else if (sym === 17) rep = 3 + take(3);
            else rep = 11 + take(7);
            if (k + rep > hlit + hdist) throw new Bad();
            while (rep--) lengths[k++] = val;
          }
          if (!lengths[256]) throw new Bad();
          lit = huffman(lengths.subarray(0, hlit)); dist = huffman(lengths.subarray(hlit));
        } else throw new Bad();
        for (;;) {
          var s = decode(lit);
          if (s < 256) { put(s); continue; }
          if (s === 256) break;
          s -= 257;
          if (s >= 29) throw new Bad();
          var length = LBASE[s] + take(LEXT[s]);
          var ds = decode(dist);
          if (ds >= 30) throw new Bad();
          var back = DBASE[ds] + take(DEXT[ds]);
          if (back > len) throw new Bad();
          while (length--) put(out[len - back]);
        }
      } while (!last);
    } catch (e) {
      if (e instanceof Bad) return len >= 16 ? out.subarray(0, len) : null;
      throw e;
    }
    return len >= 16 ? out.subarray(0, len) : null;
  }

  // A STEP file's header names the folder it was exported to and often the person: FILE_NAME('<path>', time,
  // (author), (organization), preprocessor, system, authorization). The copy in the zip carries the bare file name,
  // 'Fixture Builder' as author and no organization or authorization.
  function cleanStep(bytes, bareName) {
    var q = "'(?:[^']|'')*'";
    var list = '\\(\\s*(?:' + q + '\\s*(?:,\\s*' + q + '\\s*)*)?\\)';
    var pattern = new RegExp('FILE_NAME\\s*\\(\\s*' + q + '\\s*,\\s*(' + q + ')\\s*,\\s*' + list + '\\s*,\\s*' + list +
                             '\\s*,\\s*(' + q + ')\\s*,\\s*(' + q + ')\\s*,\\s*' + q + '\\s*\\)', 'gi');
    var name = bareName.replace(/'/g, "''");
    var text = latin1(bytes).replace(pattern, function (m, time, pre, sys) {
      return "FILE_NAME('" + name + "'," + time + ",('Fixture Builder'),('')," + pre + ',' + sys + ",'')";
    });
    var out = new Uint8Array(text.length);
    for (var i = 0; i < text.length; i++) out[i] = text.charCodeAt(i) & 0xFF;
    return out;
  }

  // The zip itself: stored entries (no compression; CAD files barely shrink) with CRC-32, which every unzipper,
  // Windows' own included, reads.
  var CRC = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
    return t;
  })();
  function crc32(bytes) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) c = CRC[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }
  function utf8Bytes(text) { return new TextEncoder().encode(text); }
  function zip(entries) {
    var parts = [], central = [], offset = 0;
    var now = new Date();
    var time = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
    var date = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
    function header(size) { var b = new Uint8Array(size); return { b: b, v: new DataView(b.buffer) }; }
    entries.forEach(function (e) {
      var name = utf8Bytes(e.name), data = e.data, crc = crc32(data);
      var h = header(30);
      h.v.setUint32(0, 0x04034b50, true); h.v.setUint16(4, 20, true); h.v.setUint16(6, 0x0800, true);
      h.v.setUint16(8, 0, true); h.v.setUint16(10, time, true); h.v.setUint16(12, date, true);
      h.v.setUint32(14, crc, true); h.v.setUint32(18, data.length, true); h.v.setUint32(22, data.length, true);
      h.v.setUint16(26, name.length, true); h.v.setUint16(28, 0, true);
      var c = header(46);
      c.v.setUint32(0, 0x02014b50, true); c.v.setUint16(4, 20, true); c.v.setUint16(6, 20, true); c.v.setUint16(8, 0x0800, true);
      c.v.setUint16(10, 0, true); c.v.setUint16(12, time, true); c.v.setUint16(14, date, true);
      c.v.setUint32(16, crc, true); c.v.setUint32(20, data.length, true); c.v.setUint32(24, data.length, true);
      c.v.setUint16(28, name.length, true); c.v.setUint32(42, offset, true);
      parts.push(h.b, name, data);
      central.push(c.b, name);
      offset += 30 + name.length + data.length;
    });
    var size = central.reduce(function (s, b) { return s + b.length; }, 0);
    var end = header(22);
    end.v.setUint32(0, 0x06054b50, true); end.v.setUint16(8, entries.length, true); end.v.setUint16(10, entries.length, true);
    end.v.setUint32(12, size, true); end.v.setUint32(16, offset, true);
    var all = parts.concat(central, [end.b]);
    var out = new Uint8Array(all.reduce(function (s, b) { return s + b.length; }, 0)), at = 0;
    all.forEach(function (b) { out.set(b, at); at += b.length; });
    return out;
  }

  // Creo numbers each save (p01a.prt.1, p01a.prt.2 ...): the newest one is the file. files: {name: bytes}.
  function newest(files, name) {
    var best = null, bestN = -1, low = name.toLowerCase();
    Object.keys(files).forEach(function (f) {
      var l = f.toLowerCase(), n = 0;
      if (l !== low) {
        if (l.indexOf(low + '.') !== 0 || !/^\d+$/.test(l.slice(low.length + 1))) return;
        n = parseInt(l.slice(low.length + 1), 10);
      }
      if (n > bestN) { best = f; bestN = n; }
    });
    return best;
  }

  // The zip for one run: rows (results.json, parsed), log text, files {name: Uint8Array} the person picked, who
  // (names Creo told us), label (the folder name inside the zip). Returns {zip, rows, left, missing}.
  function pack(rows, log, files, who, label) {
    var privacy = new Privacy(who);
    var entries = [], left = [], missing = [];
    rows = JSON.parse(JSON.stringify(rows));
    rows.forEach(function (row) {
      if (row.status !== 'ok') return;
      var mine = [], leaked = [];
      (row.files || []).forEach(function (file) {
        var stem = file.replace(/\.[^.]+$/, '');
        var source = /\.step$/i.test(file) ? (newest(files, stem + '.stp') || newest(files, stem + '.step')) : newest(files, file);
        if (!source) { missing.push(file); return; }
        var bytes = files[source];
        if (/\.step$/i.test(file)) bytes = cleanStep(bytes, file);
        if (privacy.leaks(bytes)) leaked.push(file); else mine.push({ name: label + '/' + file, data: bytes });
      });
      if (leaked.length) {
        row.status = 'failed';
        row.error = 'privacy: ' + leaked.join(', ') + ' contains a folder or name that points at you (Creo writes the folder it ' +
                    'saves in); left out of the zip. Run again in C:\\Users\\Public\\FixtureOut.';
        row.files = [];
        left = left.concat(leaked);
        return;
      }
      if (mine.length < (row.files || []).length) {
        row.status = 'failed';
        row.error = 'missing from the files you picked: ' + (row.files || []).filter(function (f) {
          return !mine.some(function (m) { return m.name === label + '/' + f; });
        }).join(', ') + ' (pick the whole working folder)';
        row.files = [];
        return;
      }
      entries = entries.concat(mine);
    });
    [['results.json', JSON.stringify(rows, null, 1)], ['FixtureBuilder.log', log || '']].forEach(function (t) {
      var clean = privacy.scrub(t[1]);
      if (privacy.hitText(clean)) { left.push(t[0]); return; }
      entries.push({ name: label + '/' + t[0], data: utf8Bytes(clean) });
    });
    return { zip: zip(entries), rows: rows, left: left, missing: missing };
  }

  return { Privacy: Privacy, wordPattern: wordPattern, inflate: inflate, streamStart: streamStart, cleanStep: cleanStep,
           crc32: crc32, zip: zip, newest: newest, pack: pack,
           patterns: { profile: PROFILE, home: HOME, unc: UNC, tail: TAIL, common: COMMON } };
})();
