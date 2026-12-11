/* منضّف الإكسل — منطق التنضيف.
   كل الحساب جوه المتصفح. الملف ما بيتبعتش لأي سيرفر. */
(function (root) {
  'use strict';

  var DEFAULT_OPTIONS = {
    headerRow: true,
    trimSpaces: true,
    normalizeDates: true,
    dateFormat: 'iso',      // 'iso' => 2024-01-05   |   'dmy' => 05/01/2024
    removeDuplicates: true,
    unifyHeaders: true,
    removeEmptyRows: true,
    numbersAsText: true
  };

  /* ---------- نصوص ---------- */

  function pad2(n) { n = String(n); return n.length < 2 ? '0' + n : n; }

  function collapseSpaces(v) {
    return String(v)
      .replace(/[\s\u00A0\u2000-\u200B\u202F\u205F\u3000]+/g, ' ')
      .trim();
  }

  function isBlank(v) {
    if (v === null || v === undefined) return true;
    if (typeof v === 'string') return v.trim() === '';
    return false;
  }

  function isDateObject(v) {
    return v && typeof v === 'object' && v.__date;
  }

  /* ---------- تواريخ ---------- */

  function isDateFmt(z) {
    if (!z || typeof z !== 'string') return false;
    var s = z
      .replace(/\[[^\]]*\]/g, '')
      .replace(/"[^"]*"/g, '')
      .replace(/\\./g, '');
    if (/general/i.test(s)) return false;
    return /[yd]/i.test(s);           // لازم يكون فيها يوم أو سنة
  }

  function validParts(y, m, d, H, M) {
    if (!(y >= 1900 && y <= 2200)) return null;
    if (!(m >= 1 && m <= 12)) return null;
    if (!(d >= 1 && d <= 31)) return null;
    var dim = new Date(Date.UTC(y, m, 0)).getUTCDate();
    if (d > dim) return null;
    var hh = null, mm = null;
    if (H !== undefined && H !== null && H !== '') {
      hh = +H; mm = (M === undefined || M === null || M === '') ? 0 : +M;
      if (!(hh >= 0 && hh <= 23) || !(mm >= 0 && mm <= 59)) return null;
    }
    return { y: y, m: m, d: d, H: hh, M: mm };
  }

  function formatParts(p, fmt) {
    if (!p) return '';
    var date = fmt === 'dmy'
      ? pad2(p.d) + '/' + pad2(p.m) + '/' + p.y
      : p.y + '-' + pad2(p.m) + '-' + pad2(p.d);
    var hasTime = (p.H !== null && p.H !== undefined) && !(p.H === 0 && (!p.M || p.M === 0));
    var time = hasTime ? ' ' + pad2(p.H) + ':' + pad2(p.M || 0) : '';
    return date + time;
  }

  function looksLikeDate(text) {
    return /^\d{1,4}[-\/]\d{1,2}[-\/]\d{1,4}(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?$/.test(String(text).trim());
  }

  /* نص شكله تاريخ: 2024-01-05 أو 5/1/2024 أو 5-1-2024 (+ وقت اختياري) */
  function partsFromText(text, dayFirst) {
    var t = String(text).trim();
    var m = /^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::\d{2})?)?$/.exec(t);
    if (m) return validParts(+m[1], +m[2], +m[3], m[4], m[5]);
    m = /^(\d{1,2})[-\/](\d{1,2})[-\/](\d{2,4})(?:[ T](\d{1,2}):(\d{2})(?::\d{2})?)?$/.exec(t);
    if (m) {
      var a = +m[1], b = +m[2], y = +m[3];
      if (m[3].length === 2) y += (y < 70 ? 2000 : 1900);
      var day, mon;
      if (a > 12 && b <= 12) { day = a; mon = b; }
      else if (b > 12 && a <= 12) { day = b; mon = a; }
      else if (dayFirst) { day = a; mon = b; }
      else { mon = a; day = b; }
      return validParts(y, mon, day, m[4], m[5]);
    }
    return null;
  }

  /* ---------- أرقام مخزّنة كنص ---------- */

  function numberFromText(text) {
    var t = String(text).trim();
    if (t === '') return { skip: 'blank' };

    if (/^[-+]?\d+$/.test(t)) {
      var digits = t.replace(/^[-+]/, '');
      if (digits.length > 1 && digits.charAt(0) === '0') return { skip: 'leadingZero' };
      if (digits.length > 15) return { skip: 'tooLong' };
      return { value: Number(t) };
    }
    if (/^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) {
      var plain = t.replace(/,/g, '');
      if (plain.replace(/^[-+]/, '').replace('.', '').length > 15) return { skip: 'tooLong' };
      return { value: Number(plain), plain: plain };
    }
    if (/^[-+]?\d+\.\d+$/.test(t) || /^[-+]?0\.\d+$/.test(t)) {
      if (t.replace(/^[-+]/, '').replace('.', '').length > 15) return { skip: 'tooLong' };
      var n = Number(t);
      if (!isFinite(n)) return { skip: 'notNumber' };
      return { value: n };
    }
    return { skip: 'notNumber' };
  }

  /* ---------- تحويل الشيت لشبكة قيم ---------- */

  function valueFromCell(XLSX, cell) {
    if (!cell) return null;
    if (cell.t === 'n') {
      if (cell.z && isDateFmt(cell.z) && XLSX.SSF && XLSX.SSF.parse_date_code) {
        var p = XLSX.SSF.parse_date_code(cell.v);
        if (p) return { __date: { y: p.y, m: p.m, d: p.d, H: p.H, M: p.M } };
      }
      return cell.v;
    }
    if (cell.t === 'd') {
      var dt = (cell.v instanceof Date) ? cell.v : new Date(cell.v);
      if (isNaN(dt.getTime())) return cell.v;
      return { __date: { y: dt.getFullYear(), m: dt.getMonth() + 1, d: dt.getDate(), H: dt.getHours(), M: dt.getMinutes() } };
    }
    if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
    if (cell.t === 'e') return cell.w || '';
    return cell.v;
  }

  function gridFromSheet(XLSX, ws) {
    if (!ws || !ws['!ref']) return [];
    var range = XLSX.utils.decode_range(ws['!ref']);
    var rows = [];
    for (var R = range.s.r; R <= range.e.r; R++) {
      var row = [];
      for (var C = range.s.c; C <= range.e.c; C++) {
        row.push(valueFromCell(XLSX, ws[XLSX.utils.encode_cell({ r: R, c: C })]));
      }
      rows.push(row);
    }
    return rows;
  }

  /* ---------- تنضيف شيت واحد ---------- */

  function cellToText(v) {
    if (v === null || v === undefined) return '';
    if (isDateObject(v)) return formatParts(v.__date, 'iso');
    return String(v);
  }

  function cleanSheet(name, grid, opts) {
    var o = Object.assign({}, DEFAULT_OPTIONS, opts || {});
    var steps = [];
    var rows = grid.map(function (r) { return r.slice(); });
    var rowsIn = rows.length;
    var width = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
    rows = rows.map(function (r) { var c = r.slice(); while (c.length < width) c.push(null); return c; });

    /* أعمدة فاضية في الآخر */
    var lastCol = width - 1;
    while (lastCol >= 0 && rows.every(function (r) { return isBlank(r[lastCol]); })) lastCol--;
    var droppedCols = width - 1 - lastCol;
    var cols = lastCol + 1;
    rows = rows.map(function (r) { return r.slice(0, cols); });

    if (cols <= 0) {
      return {
        name: name, rowsIn: rowsIn, rowsOut: 0, cols: 0, headers: [], rows: [],
        droppedCols: 0, steps: [], empty: true
      };
    }

    /* عناوين الأعمدة */
    var headers, body;
    if (o.headerRow && rows.length) {
      headers = rows[0].map(function (v) { return cellToText(v); });
      body = rows.slice(1);
    } else {
      headers = [];
      for (var i = 0; i < cols; i++) headers.push('عمود ' + (i + 1));
      body = rows;
    }
    var headersBefore = headers.slice();

    if (o.headerRow && o.unifyHeaders) {
      var seen = {};
      var changed = [];
      headers = headers.map(function (h, idx) {
        var before = h;
        var after = collapseSpaces(h);
        if (after === '') after = 'عمود ' + (idx + 1);
        var base = after, k = 2;
        while (Object.prototype.hasOwnProperty.call(seen, after)) { after = base + ' (' + k + ')'; k++; }
        seen[after] = true;
        if (before !== after) changed.push({ col: idx + 1, before: before, after: after });
        return after;
      });
      steps.push({
        key: 'unifyHeaders',
        label: 'توحيد عناوين الأعمدة',
        count: changed.length,
        unit: changed.length === 1 ? 'عنوان' : 'عنوان',
        items: changed.slice(0, 6),
        more: Math.max(0, changed.length - 6)
      });
    }

    /* الفراغات الزايدة */
    var trimCount = 0;
    if (o.trimSpaces) {
      body = body.map(function (r) {
        return r.map(function (v) {
          if (typeof v === 'string') {
            var after = collapseSpaces(v);
            if (after !== v) { trimCount++; return after; }
          }
          return v;
        });
      });
      steps.push({ key: 'trimSpaces', label: 'حذف الفراغات الزايدة', count: trimCount, unit: 'خلية' });
    }

    /* التواريخ */
    var dateCount = 0, dateExamples = [], badDates = 0;
    if (o.normalizeDates) {
      body = body.map(function (r) {
        return r.map(function (v) {
          var before = null, parts = null;
          if (isDateObject(v)) { parts = v.__date; before = formatParts(parts, 'iso'); }
          else if (typeof v === 'string' && v.trim() !== '') {
            parts = partsFromText(v, true);
            if (parts) before = v;
            else if (looksLikeDate(v)) badDates++;
          }
          if (!parts) return v;
          var after = formatParts(parts, o.dateFormat);
          if (after === before && typeof v === 'string') return v;
          if (typeof v === 'string' && after === v) return v;
          dateCount++;
          if (dateExamples.length < 4 && before !== after) dateExamples.push({ before: before, after: after });
          return after;
        });
      });
      steps.push({
        key: 'normalizeDates', label: 'توحيد شكل التواريخ', count: dateCount, unit: 'تاريخ', items: dateExamples,
        note: badDates ? ('سيبنا ' + badDates + ' خلية شكلها تاريخ بس مش تاريخ صحيح (زي 31/2)') : ''
      });
    }

    /* الأرقام المخزّنة كنص */
    var numCount = 0, numSkipped = 0, numExamples = [], skipReasons = { leadingZero: 0, tooLong: 0 };
    if (o.numbersAsText) {
      body = body.map(function (r) {
        return r.map(function (v) {
          if (typeof v !== 'string' || v.trim() === '') return v;
          var res = numberFromText(v);
          if (res.skip) {
            if (res.skip === 'leadingZero' || res.skip === 'tooLong') {
              numSkipped++;
              skipReasons[res.skip]++;
            }
            return v;
          }
          numCount++;
          if (numExamples.length < 4) numExamples.push({ before: v, after: String(res.value) });
          return res.value;
        });
      });
      steps.push({
        key: 'numbersAsText', label: 'تبويب الأرقام المخزّنة كنص',
        count: numCount, unit: 'خلية', items: numExamples,
        note: numSkipped ? ('سيبنا ' + numSkipped + ' خلية زي ما هي: ' +
          (skipReasons.leadingZero ? skipReasons.leadingZero + ' بادئة صفر (زي أرقام الموبايل والأكواد)' : '') +
          (skipReasons.leadingZero && skipReasons.tooLong ? ' و ' : '') +
          (skipReasons.tooLong ? skipReasons.tooLong + ' أطول من 15 رقم' : '')) : ''
      });
    }

    /* الصفوف الفاضية */
    var emptyRemoved = 0;
    if (o.removeEmptyRows) {
      var kept = [];
      body.forEach(function (r) {
        var blank = r.every(isBlank);
        if (blank) emptyRemoved++; else kept.push(r);
      });
      body = kept;
      steps.push({ key: 'removeEmptyRows', label: 'حذف الصفوف الفاضية', count: emptyRemoved, unit: 'صف' });
    }

    /* الصفوف المكررة */
    var dupRemoved = 0, dupGroups = 0;
    if (o.removeDuplicates) {
      var seenRows = {}, out = [];
      body.forEach(function (r) {
        var key = r.map(function (v) { return isBlank(v) ? '' : String(v); }).join('\u0001');
        if (Object.prototype.hasOwnProperty.call(seenRows, key)) {
          if (seenRows[key] === 1) dupGroups++;
          seenRows[key]++;
          dupRemoved++;
        } else {
          seenRows[key] = 1;
          out.push(r);
        }
      });
      body = out;
      steps.push({ key: 'removeDuplicates', label: 'حذف الصفوف المكررة', count: dupRemoved, unit: 'صف', note: dupGroups ? ('في ' + dupGroups + ' مجموعة مكررة') : '' });
    }

    return {
      name: name,
      rowsIn: rowsIn,
      rowsOut: body.length,
      cols: cols,
      headers: headers,
      headersBefore: headersBefore,
      rows: body,
      droppedCols: droppedCols,
      steps: steps,
      empty: false
    };
  }

  function cleanWorkbook(XLSX, wb, opts) {
    return wb.SheetNames.map(function (nm) {
      return cleanSheet(nm, gridFromSheet(XLSX, wb.Sheets[nm]), opts);
    });
  }

  var api = {
    DEFAULT_OPTIONS: DEFAULT_OPTIONS,
    cleanSheet: cleanSheet,
    cleanWorkbook: cleanWorkbook,
    gridFromSheet: gridFromSheet,
    collapseSpaces: collapseSpaces,
    partsFromText: partsFromText,
    formatParts: formatParts,
    numberFromText: numberFromText,
    isDateFmt: isDateFmt
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.Cleaner = api;
})(typeof window !== 'undefined' ? window : this);
/* أدوات إكسل — المنطق المشترك: قراءة، كتابة، دمج، تقسيم، تحويل، مقارنة، ZIP.
   كل الحساب جوه المتصفح. مفيش أي طلب شبكة. */
(function (root) {
  'use strict';

  var Cleaner = root.Cleaner || (typeof require === 'function' ? require('./core-clean.js') : null);
  var XLSX = root.XLSX || (typeof require === 'function' ? require('../vendor/xlsx.full.min.js') : null);

  /* ---------- قيم الخلايا ---------- */

  function isDateObj(v) { return v && typeof v === 'object' && v.__date; }

  function dateToJS(v) {
    var p = v.__date;
    return new Date(p.y, p.m - 1, p.d, p.H || 0, p.M || 0, 0);
  }

  function toText(v) {
    if (v === null || v === undefined) return '';
    if (isDateObj(v)) return Cleaner ? Cleaner.formatParts(v.__date, 'iso') : String(v.__date.y);
    if (v instanceof Date) return isoDate(v);
    return String(v);
  }

  function pad2(n) { n = String(n); return n.length < 2 ? '0' + n : n; }

  function isoDate(d) {
    var s = d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
    if (d.getHours() || d.getMinutes()) s += ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes());
    return s;
  }

  function isBlank(v) {
    if (v === null || v === undefined) return true;
    if (typeof v === 'string') return v.trim() === '';
    return false;
  }

  function gridFromSheet(ws) {
    if (!ws || !ws['!ref']) return [];
    var range = XLSX.utils.decode_range(ws['!ref']);
    var rows = [];
    for (var R = range.s.r; R <= range.e.r; R++) {
      var row = [];
      for (var C = range.s.c; C <= range.e.c; C++) {
        var cell = ws[XLSX.utils.encode_cell({ r: R, c: C })];
        row.push(cell ? cellValue(cell) : null);
      }
      rows.push(row);
    }
    return rows;
  }

  function cellValue(cell) {
    if (!cell) return null;
    if (cell.t === 'n') {
      if (cell.z && Cleaner && Cleaner.isDateFmt(cell.z) && XLSX.SSF && XLSX.SSF.parse_date_code) {
        var p = XLSX.SSF.parse_date_code(cell.v);
        if (p) return { __date: { y: p.y, m: p.m, d: p.d, H: p.H, M: p.M } };
      }
      return cell.v;
    }
    if (cell.t === 'd') {
      var dt = (cell.v instanceof Date) ? cell.v : new Date(cell.v);
      if (isNaN(dt.getTime())) return cell.v;
      return { __date: { y: dt.getFullYear(), m: dt.getMonth() + 1, d: dt.getDate(), H: dt.getHours(), M: dt.getMinutes() } };
    }
    if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
    if (cell.t === 'e') return cell.w || '';
    return cell.v;
  }

  function cellOut(v) {
    if (isDateObj(v)) return dateToJS(v);
    if (v === undefined) return null;
    return v;
  }

  function aoaToSheet(rows) {
    var out = rows.map(function (r) { return r.map(cellOut); });
    return XLSX.utils.aoa_to_sheet(out, { cellDates: true });
  }

  function wbFromSheets(sheets) {
    var wb = XLSX.utils.book_new();
    var used = {};
    sheets.forEach(function (s) {
      var name = safeSheetName(s.name, used);
      XLSX.utils.book_append_sheet(wb, aoaToSheet(s.rows), name);
    });
    return wb;
  }

  function safeSheetName(name, used) {
    var base = String(name == null ? 'شيت' : name).replace(/[\\\/\?\*\[\]:]/g, ' ').replace(/\s+/g, ' ').trim();
    if (!base) base = 'شيت';
    base = base.slice(0, 31);
    var out = base, k = 2;
    while (used[out.toLowerCase()]) { out = (base.slice(0, 28) + ' (' + k + ')'); k++; }
    used[out.toLowerCase()] = true;
    return out;
  }

  function safeFileName(name) {
    var base = String(name == null ? 'ملف' : name).replace(/[\\\/\?\*\[\]:<>|"]/g, ' ').replace(/\s+/g, ' ').trim();
    return base || 'ملف';
  }

  function maxWidth(rows) {
    return rows.reduce(function (m, r) { return Math.max(m, r ? r.length : 0); }, 0);
  }

  function padRows(rows, width) {
    return rows.map(function (r) {
      var c = (r || []).slice();
      while (c.length < width) c.push(null);
      return c;
    });
  }

  function sheetInfo(wb) {
    return wb.SheetNames.map(function (nm) {
      var ws = wb.Sheets[nm];
      var ref = ws && ws['!ref'];
      var rows = 0, cols = 0;
      if (ref) { var rg = XLSX.utils.decode_range(ref); rows = rg.e.r - rg.s.r + 1; cols = rg.e.c - rg.s.c + 1; }
      return { name: nm, rows: rows, cols: cols, empty: !ref };
    });
  }

  function decodeText(buf) {
    var bytes = new Uint8Array(buf);
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    } catch (e) {
      try { return new TextDecoder('windows-1256').decode(bytes); }
      catch (e2) { return new TextDecoder('utf-8').decode(bytes); }
    }
  }

  function isCsvName(name) { return /\.(csv|txt|tsv)$/i.test(String(name)); }

  function readWorkbook(buf, fileName) {
    var name = String(fileName || '');
    if (isCsvName(name)) {
      var text = decodeText(buf).replace(/^\uFEFF/, '');
      var wb = XLSX.read(text, { type: 'string', raw: true });
      return wb;
    }
    return XLSX.read(new Uint8Array(buf), { type: 'array', cellNF: true, cellDates: false });
  }

  function writeWorkbook(wb) {
    return XLSX.write(wb, { bookType: 'xlsx', type: 'array', cellDates: true, compression: true });
  }

  /* ---------- ZIP (من غير ضغط) لتنزيل أكتر من ملف مرة واحدة ---------- */

  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(buf) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function zipStore(files) {
    var enc = new TextEncoder();
    var entries = files.map(function (f) {
      var data = f.data instanceof Uint8Array ? f.data : new Uint8Array(f.data);
      return { name: enc.encode(f.name), data: data, crc: crc32(data) };
    });
    var total = 0;
    entries.forEach(function (e) { total += 30 + e.name.length + e.data.length + 46 + e.name.length; });
    total += 22;
    var out = new Uint8Array(total);
    var view = new DataView(out.buffer);
    var pos = 0;
    var offset = 0;
    var cdStart;

    entries.forEach(function (e) {
      e.offset = offset;
      view.setUint32(pos, 0x04034b50, true); pos += 4;
      view.setUint16(pos, 20, true); pos += 2;
      view.setUint16(pos, 0x0800, true); pos += 2;
      view.setUint16(pos, 0, true); pos += 2;
      view.setUint16(pos, 0, true); pos += 2;
      view.setUint16(pos, 0x21, true); pos += 2;
      view.setUint32(pos, e.crc, true); pos += 4;
      view.setUint32(pos, e.data.length, true); pos += 4;
      view.setUint32(pos, e.data.length, true); pos += 4;
      view.setUint16(pos, e.name.length, true); pos += 2;
      view.setUint16(pos, 0, true); pos += 2;
      out.set(e.name, pos); pos += e.name.length;
      out.set(e.data, pos); pos += e.data.length;
      offset = pos;
    });

    cdStart = pos;
    entries.forEach(function (e) {
      view.setUint32(pos, 0x02014b50, true); pos += 4;
      view.setUint16(pos, 20, true); pos += 2;
      view.setUint16(pos, 20, true); pos += 2;
      view.setUint16(pos, 0x0800, true); pos += 2;
      view.setUint16(pos, 0, true); pos += 2;
      view.setUint16(pos, 0, true); pos += 2;
      view.setUint16(pos, 0x21, true); pos += 2;
      view.setUint32(pos, e.crc, true); pos += 4;
      view.setUint32(pos, e.data.length, true); pos += 4;
      view.setUint32(pos, e.data.length, true); pos += 4;
      view.setUint16(pos, e.name.length, true); pos += 2;
      view.setUint16(pos, 0, true); pos += 2;
      view.setUint16(pos, 0, true); pos += 2;
      view.setUint16(pos, 0, true); pos += 2;
      view.setUint16(pos, 0, true); pos += 2;
      view.setUint32(pos, 0, true); pos += 4;
      view.setUint32(pos, e.offset, true); pos += 4;
      out.set(e.name, pos); pos += e.name.length;
    });

    view.setUint32(pos, 0x06054b50, true); pos += 4;
    view.setUint16(pos, 0, true); pos += 2;
    view.setUint16(pos, 0, true); pos += 2;
    view.setUint16(pos, entries.length, true); pos += 2;
    view.setUint16(pos, entries.length, true); pos += 2;
    view.setUint32(pos, pos + 4 - cdStart - 4 - 12, true); pos += 4;
    view.setUint32(pos, cdStart, true); pos += 4;
    view.setUint16(pos, 0, true); pos += 2;
    return out.slice(0, pos);
  }

  /* ---------- الدمج ---------- */

  function mergeSheets(inputs, opts) {
    opts = opts || {};
    var mode = opts.mode === 'append' ? 'append' : 'sheets';
    var headerRow = opts.headerRow !== false;
    var addSource = !!opts.addSource;
    var warnings = [];
    var perSheet = [];

    if (mode === 'sheets') {
      var out = [];
      inputs.forEach(function (input) {
        input.sheets.forEach(function (s) {
          var rows = s.rows.map(function (r) { return r.slice(); });
          if (addSource) {
            rows = rows.map(function (r, i) {
              var tag = i === 0 && headerRow ? ['الملف', 'الشيت'] : [input.fileName, s.name];
              return tag.concat(r);
            });
          }
          out.push({ name: s.name, rows: rows });
          perSheet.push({ file: input.fileName, sheet: s.name, rowsIn: Math.max(0, rows.length - (headerRow ? 1 : 0)) });
        });
      });
      var wb = wbFromSheets(out);
      var total = perSheet.reduce(function (a, b) { return a + b.rowsIn; }, 0);
      return { wb: wb, report: { mode: mode, sheets: perSheet, totalRows: total, warnings: warnings } };
    }

    /* وضع اللصق: كل الصفوف في شيت واحد */
    var cols = [], colPos = {}, localMaps = [];
    inputs.forEach(function (input) {
      input.sheets.forEach(function (s) {
        var rows = padRows(s.rows, maxWidth(s.rows));
        var width = maxWidth(rows);
        var hdr = headerRow ? (rows[0] || []) : [];
        var map = [];
        var seen = {};
        for (var i = 0; i < width; i++) {
          var base = headerRow ? String(toText(hdr[i])).replace(/\s+/g, ' ').trim() : '';
          if (!base) base = 'عمود ' + (i + 1);
          var key = base, k = 2;
          while (seen[key]) { key = base + ' (' + k + ')'; k++; }
          seen[key] = true;
          if (!Object.prototype.hasOwnProperty.call(colPos, key)) { colPos[key] = cols.length; cols.push(key); }
          map.push(colPos[key]);
        }
        localMaps.push({ input: input, sheet: s, rows: rows, map: map, headerRow: headerRow });
      });
    });

    var offset = addSource ? 2 : 0;
    var header = (addSource ? ['الملف', 'الشيت'] : []).concat(cols);
    var body = [];
    localMaps.forEach(function (item) {
      var start = item.headerRow ? 1 : 0;
      var count = 0;
      for (var r = start; r < item.rows.length; r++) {
        var row = new Array(header.length);
        for (var c = 0; c < row.length; c++) row[c] = null;
        if (addSource) { row[0] = item.input.fileName; row[1] = item.sheet.name; }
        var src = item.rows[r];
        for (var i = 0; i < item.map.length; i++) {
          var v = src[i];
          if (!isBlank(v)) row[offset + item.map[i]] = v;
        }
        body.push(row);
        count++;
      }
      perSheet.push({ file: item.input.fileName, sheet: item.sheet.name, rowsIn: count });
    });

    var wb2 = wbFromSheets([{ name: opts.sheetName || 'مدموج', rows: [header].concat(body) }]);
    var total2 = perSheet.reduce(function (a, b) { return a + b.rowsIn; }, 0);
    return {
      wb: wb2,
      report: { mode: 'append', sheets: perSheet, totalRows: total2, columns: cols, warnings: warnings }
    };
  }

  /* ---------- التقسيم ---------- */

  function splitRows(rows, colIndex, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var header = headerRow ? (rows[0] || []).slice() : null;
    var body = headerRow ? rows.slice(1) : rows;
    var order = [], map = {}, blankRows = 0, total = 0;
    body.forEach(function (r) {
      if (!r) return;
      var key = toText(r[colIndex]).replace(/\s+/g, ' ').trim();
      if (key === '') { key = '(فاضي)'; blankRows++; }
      if (!Object.prototype.hasOwnProperty.call(map, key)) { map[key] = []; order.push(key); }
      map[key].push(r);
      total++;
    });
    return {
      header: header,
      groups: order.map(function (k) { return { key: k, rows: map[k] }; }),
      total: total,
      blankRows: blankRows
    };
  }

  function groupsToFiles(groups, header, baseName) {
    var files = [];
    var used = {};
    groups.forEach(function (g) {
      var nm = safeSheetName(g.key, used);
      var rows = header ? [header].concat(g.rows) : g.rows;
      var wb = wbFromSheets([{ name: nm, rows: rows }]);
      files.push({ name: safeFileName(baseName) + ' - ' + nm + '.xlsx', data: new Uint8Array(writeWorkbook(wb)) });
    });
    return files;
  }

  function groupsToWorkbook(groups, header) {
    var used = {};
    var sheets = groups.map(function (g) {
      return { name: safeSheetName(g.key, used), rows: header ? [header].concat(g.rows) : g.rows };
    });
    return wbFromSheets(sheets);
  }

  /* ---------- التحويل ---------- */

  function csvCell(v) {
    if (v === null || v === undefined) return '';
    var s = toText(v);
    if (/[",\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
    return s;
  }

  function sheetToCsv(rows) {
    return rows.map(function (r) { return (r || []).map(csvCell).join(','); }).join('\r\n');
  }

  function rowsToObjects(rows, headerRow) {
    if (!rows.length) return [];
    var header = headerRow === false ? null : rows[0];
    var body = headerRow === false ? rows : rows.slice(1);
    var keys = [];
    if (header) {
      var seen = {};
      header.forEach(function (h, i) {
        var base = String(toText(h)).replace(/\s+/g, ' ').trim() || ('عمود ' + (i + 1));
        var k = base, n = 2;
        while (seen[k]) { k = base + ' (' + n + ')'; n++; }
        seen[k] = true;
        keys.push(k);
      });
    } else {
      var w = maxWidth(body);
      for (var i = 0; i < w; i++) keys.push('عمود ' + (i + 1));
    }
    return body.map(function (r) {
      var obj = {};
      keys.forEach(function (k, i) {
        var v = r ? r[i] : null;
        if (isDateObj(v)) obj[k] = toText(v);
        else if (isBlank(v)) obj[k] = null;
        else obj[k] = v;
      });
      return obj;
    });
  }

  function csvToWorkbook(files) {
    var used = {};
    var sheets = files.map(function (f) {
      var base = String(f.name).replace(/\.[^.]+$/, '');
      return { name: safeSheetName(base, used), rows: f.rows };
    });
    return wbFromSheets(sheets);
  }

  /* ---------- المقارنة ---------- */

  function normValue(v, opts) {
    if (isBlank(v)) return '';
    if (isDateObj(v)) return toText(v);
    if (typeof v === 'number') return String(v);
    var s = String(v);
    if (opts.ignoreSpaces !== false) s = s.replace(/[\s\u00A0\u2000-\u200B]+/g, ' ').trim();
    if (opts.ignoreCase !== false) s = s.toLowerCase();
    return s;
  }

  function compareRows(aRows, bRows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var keyIndex = (opts.keyIndex === null || opts.keyIndex === undefined || opts.keyIndex < 0) ? null : opts.keyIndex;
    var aHeader = headerRow ? (aRows[0] || []) : [];
    var bHeader = headerRow ? (bRows[0] || []) : [];
    var aBody = headerRow ? aRows.slice(1) : aRows;
    var bBody = headerRow ? bRows.slice(1) : bRows;
    var width = Math.max(maxWidth(aBody), maxWidth(bBody), maxWidth([aHeader]), maxWidth([bHeader]));
    var colName = function (i) {
      var h = toText((aHeader[i] !== undefined ? aHeader[i] : bHeader[i]));
      return h.trim() ? h : ('عمود ' + (i + 1));
    };

    var added = [], removed = [], changed = [], same = 0, dupA = 0, dupB = 0;

    if (keyIndex === null) {
      var n = Math.max(aBody.length, bBody.length);
      for (var i = 0; i < n; i++) {
        var a = aBody[i], b = bBody[i];
        if (!a) { added.push({ index: i + 1, row: b }); continue; }
        if (!b) { removed.push({ index: i + 1, row: a }); continue; }
        var cells = [];
        for (var c = 0; c < width; c++) {
          if (normValue(a[c], opts) !== normValue(b[c], opts)) cells.push({ col: c + 1, name: colName(c), before: a[c], after: b[c] });
        }
        if (cells.length) changed.push({ index: i + 1, before: a, after: b, cells: cells });
        else same++;
      }
      return { mode: 'position', added: added, removed: removed, changed: changed, same: same, totalA: aBody.length, totalB: bBody.length, columns: width };
    }

    function buildIndex(rows) {
      var map = {}, order = [], dups = 0;
      rows.forEach(function (r) {
        var k = normValue(r[keyIndex], opts);
        if (Object.prototype.hasOwnProperty.call(map, k)) { dups++; return; }
        map[k] = { row: r, display: toText(r[keyIndex]).trim() };
        order.push(k);
      });
      return { map: map, order: order, dups: dups };
    }
    var ia = buildIndex(aBody), ib = buildIndex(bBody);
    dupA = ia.dups; dupB = ib.dups;

    ia.order.forEach(function (k) {
      if (!Object.prototype.hasOwnProperty.call(ib.map, k)) removed.push({ key: ia.map[k].display, row: ia.map[k].row });
    });
    ib.order.forEach(function (k) {
      if (!Object.prototype.hasOwnProperty.call(ia.map, k)) added.push({ key: ib.map[k].display, row: ib.map[k].row });
    });
    ia.order.forEach(function (k) {
      if (!Object.prototype.hasOwnProperty.call(ib.map, k)) return;
      var a = ia.map[k].row, b = ib.map[k].row;
      var cells = [];
      for (var c = 0; c < width; c++) {
        if (c === keyIndex) continue;
        if (normValue(a[c], opts) !== normValue(b[c], opts)) cells.push({ col: c + 1, name: colName(c), before: a[c], after: b[c] });
      }
      if (cells.length) changed.push({ key: ia.map[k].display, before: a, after: b, cells: cells });
      else same++;
    });

    return {
      mode: 'key', keyIndex: keyIndex, keyName: colName(keyIndex),
      added: added, removed: removed, changed: changed, same: same,
      totalA: aBody.length, totalB: bBody.length, columns: width, duplicateKeys: dupA + dupB
    };
  }

  function compareToWorkbook(result, aHeader, bHeader) {
    var used = {};
    var summary = [['البند', 'العدد'], ['صفوف الملف الأول', result.totalA], ['صفوف الملف الثاني', result.totalB],
      ['صفوف متطابقة', result.same], ['صفوف مضافة', result.added.length],
      ['صفوف مشالة', result.removed.length], ['صفوف اتغيرت', result.changed.length]];
    if (result.mode === 'key') summary.push(['عمود المقارنة', result.keyName]);
    var sheets = [{ name: safeSheetName('الملخص', used), rows: summary }];

    var changedRows = [['مكان الصف / المفتاح', 'العمود', 'قبل', 'بعد']];
    result.changed.forEach(function (c) {
      var where = c.key !== undefined ? c.key : c.index;
      c.cells.forEach(function (cell) {
        changedRows.push([where, cell.name, diffCell(cell.before), diffCell(cell.after)]);
      });
    });
    sheets.push({ name: safeSheetName('متغير', used), rows: changedRows });

    var lead = result.mode === 'key' ? [] : ['مكان الصف'];
    var addedRows = [lead.concat(headerNames(aHeader, bHeader, result.columns))];
    result.added.forEach(function (r) { addedRows.push((lead.length ? [r.index] : []).concat(fill(r.row, result.columns))); });
    sheets.push({ name: safeSheetName('مضاف', used), rows: addedRows });

    var removedRows = [lead.concat(headerNames(aHeader, bHeader, result.columns))];
    result.removed.forEach(function (r) { removedRows.push((lead.length ? [r.index] : []).concat(fill(r.row, result.columns))); });
    sheets.push({ name: safeSheetName('مشال', used), rows: removedRows });

    return wbFromSheets(sheets);
  }

  function diffCell(v) {
    if (v === null || v === undefined) return null;
    if (typeof v === 'number') return v;
    return toText(v);
  }

  function headerNames(aHeader, bHeader, width) {
    var out = [];
    for (var i = 0; i < width; i++) {
      var h = toText(aHeader[i] !== undefined ? aHeader[i] : bHeader[i]);
      out.push(h.trim() ? h : ('عمود ' + (i + 1)));
    }
    return out;
  }

  function fill(row, width) {
    var out = [];
    for (var i = 0; i < width; i++) out.push(row && row[i] !== undefined ? row[i] : null);
    return out;
  }

  var api = {
    XLSX: XLSX,
    gridFromSheet: gridFromSheet,
    cellValue: cellValue,
    aoaToSheet: aoaToSheet,
    wbFromSheets: wbFromSheets,
    sheetInfo: sheetInfo,
    readWorkbook: readWorkbook,
    writeWorkbook: writeWorkbook,
    decodeText: decodeText,
    isCsvName: isCsvName,
    toText: toText,
    isoDate: isoDate,
    isDateObj: isDateObj,
    isBlank: isBlank,
    maxWidth: maxWidth,
    safeSheetName: safeSheetName,
    safeFileName: safeFileName,
    zipStore: zipStore,
    crc32: crc32,
    mergeSheets: mergeSheets,
    splitRows: splitRows,
    groupsToFiles: groupsToFiles,
    groupsToWorkbook: groupsToWorkbook,
    sheetToCsv: sheetToCsv,
    csvCell: csvCell,
    rowsToObjects: rowsToObjects,
    csvToWorkbook: csvToWorkbook,
    compareRows: compareRows,
    compareToWorkbook: compareToWorkbook
  };

  root.XT = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
/* أدوات إكسل — محرّك التحليل: تجميع، جدول محوري، إحصاءات.
   كل الحساب جوه المتصفح، مفيش أي طلب شبكة. */
(function (root) {
  'use strict';

  var XT = root.XT || (typeof require === 'function' ? require('./core-tools.js') : null);

  function toNum(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    if (v === null || v === undefined) return null;
    if (typeof v === 'object' && v.__date) return null;
    var s = String(v).replace(/[\s\u00A0\u200F\u200E]/g, '').replace(/,/g, '').replace(/٬/g, '');
    if (s === '' || !/^[-+]?\d*\.?\d+(e[-+]?\d+)?$/i.test(s)) return null;
    var n = Number(s);
    return isFinite(n) ? n : null;
  }

  function text(v) {
    if (v === null || v === undefined) return '';
    return String(XT.toText(v)).replace(/\s+/g, ' ').trim();
  }

  function colName(header, i) {
    var h = text(header ? header[i] : '');
    return h || ('عمود ' + (i + 1));
  }

  function prepare(rows, headerRow) {
    var header = headerRow === false ? null : (rows[0] || []);
    var body = headerRow === false ? rows.slice() : rows.slice(1);
    return { header: header, body: body, width: XT.maxWidth(rows) };
  }

  /* ---------- تجميع حسب عمود ---------- */

  var AGGS = { sum: 'مجموع', count: 'عدد', avg: 'متوسط', max: 'أكبر', min: 'أصغر', distinct: 'قيم مختلفة' };

  function aggregate(values, aggs) {
    var nums = [], seen = {}, distinct = 0, filled = 0;
    values.forEach(function (v) {
      var t = text(v);
      if (t !== '') {
        filled++;
        if (!Object.prototype.hasOwnProperty.call(seen, t)) { seen[t] = 1; distinct++; }
      }
      var n = toNum(v);
      if (n !== null) nums.push(n);
    });
    var sum = nums.reduce(function (a, b) { return a + b; }, 0);
    var out = { rows: values.length, filled: filled, numeric: nums.length, distinct: distinct };
    aggs.forEach(function (a) {
      if (a === 'sum') out.sum = nums.length ? sum : null;
      if (a === 'count') out.count = values.length;
      if (a === 'avg') out.avg = nums.length ? sum / nums.length : null;
      if (a === 'max') out.max = nums.length ? Math.max.apply(null, nums) : null;
      if (a === 'min') out.min = nums.length ? Math.min.apply(null, nums) : null;
      if (a === 'distinct') out.distinct = distinct;
    });
    return out;
  }

  function groupBy(rows, opts) {
    opts = opts || {};
    var p = prepare(rows, opts.headerRow);
    var keyIndex = opts.keyIndex, valueIndex = opts.valueIndex;
    var aggs = opts.aggs && opts.aggs.length ? opts.aggs : ['sum', 'count', 'avg'];
    var map = {}, order = [];
    p.body.forEach(function (r) {
      if (!r) return;
      var key = text(r[keyIndex]);
      if (key === '') key = '(فاضي)';
      if (!Object.prototype.hasOwnProperty.call(map, key)) { map[key] = []; order.push(key); }
      map[key].push(valueIndex === null || valueIndex === undefined ? null : r[valueIndex]);
    });
    var groups = order.map(function (k) {
      var agg = aggregate(map[k], aggs);
      agg.key = k;
      return agg;
    });
    var sortKey = aggs.indexOf('sum') >= 0 ? 'sum' : (aggs.indexOf('count') >= 0 ? 'count' : aggs[0]);
    groups.sort(function (a, b) {
      var av = a[sortKey], bv = b[sortKey];
      if (av === null || av === undefined) return 1;
      if (bv === null || bv === undefined) return -1;
      return bv - av;
    });
    var totals = aggregate(p.body.map(function (r) { return valueIndex === null || valueIndex === undefined ? null : r[valueIndex]; }), aggs);
    return {
      keyName: colName(p.header, keyIndex),
      valueName: valueIndex === null || valueIndex === undefined ? '' : colName(p.header, valueIndex),
      aggs: aggs, groups: groups, totals: totals, rows: p.body.length
    };
  }

  /* ---------- جدول محوري ---------- */

  function pivotTable(rows, opts) {
    opts = opts || {};
    var p = prepare(rows, opts.headerRow);
    var rowIndex = opts.rowIndex;
    var colIndex = (opts.colIndex === null || opts.colIndex === undefined || opts.colIndex < 0) ? null : opts.colIndex;
    var valueIndex = (opts.valueIndex === null || opts.valueIndex === undefined) ? null : opts.valueIndex;
    var agg = opts.agg || 'sum';

    var rowKeys = [], colKeys = [], cellMap = {}, rowMap = {};
    p.body.forEach(function (r) {
      if (!r) return;
      var rk = text(r[rowIndex]); if (rk === '') rk = '(فاضي)';
      var ck = colIndex === null ? 'الإجمالي' : text(r[colIndex]); if (ck === '') ck = '(فاضي)';
      if (!Object.prototype.hasOwnProperty.call(rowMap, rk)) { rowMap[rk] = {}; rowKeys.push(rk); }
      if (colKeys.indexOf(ck) < 0) colKeys.push(ck);
      var key = rk + '\u0001' + ck;
      if (!cellMap[key]) cellMap[key] = [];
      cellMap[key].push(valueIndex === null ? null : r[valueIndex]);
    });

    function valueOf(list) {
      if (!list) return null;
      var a = aggregate(list, [agg]);
      if (agg === 'count') return a.count;
      if (agg === 'distinct') return a.distinct;
      return a[agg];
    }

    var cells = rowKeys.map(function (rk) {
      return colKeys.map(function (ck) { return valueOf(cellMap[rk + '\u0001' + ck]); });
    });
    var rowTotals = rowKeys.map(function (rk) {
      var all = [];
      colKeys.forEach(function (ck) { if (cellMap[rk + '\u0001' + ck]) all = all.concat(cellMap[rk + '\u0001' + ck]); });
      return valueOf(all);
    });
    var colTotals = colKeys.map(function (ck) {
      var all = [];
      rowKeys.forEach(function (rk) { if (cellMap[rk + '\u0001' + ck]) all = all.concat(cellMap[rk + '\u0001' + ck]); });
      return valueOf(all);
    });
    var allValues = [];
    Object.keys(cellMap).forEach(function (k) { allValues = allValues.concat(cellMap[k]); });

    var order = rowKeys.map(function (k, i) { return i; });
    order.sort(function (a, b) {
      var av = rowTotals[a], bv = rowTotals[b];
      if (av === null) return 1;
      if (bv === null) return -1;
      return bv - av;
    });

    return {
      rowName: colName(p.header, rowIndex),
      colName: colIndex === null ? '' : colName(p.header, colIndex),
      valueName: valueIndex === null ? 'الصفوف' : colName(p.header, valueIndex),
      agg: agg, aggLabel: AGGS[agg] || agg,
      rowKeys: order.map(function (i) { return rowKeys[i]; }),
      colKeys: colKeys,
      cells: order.map(function (i) { return cells[i]; }),
      rowTotals: order.map(function (i) { return rowTotals[i]; }),
      colTotals: colTotals,
      grand: valueOf(allValues),
      rows: p.body.length
    };
  }

  /* ---------- إحصاءات عمود ---------- */

  function median(nums) {
    if (!nums.length) return null;
    var s = nums.slice().sort(function (a, b) { return a - b; });
    var m = Math.floor(s.length / 2);
    return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
  }

  function columnStats(rows, colIndex, opts) {
    opts = opts || {};
    var p = prepare(rows, opts.headerRow);
    var values = p.body.map(function (r) { return r ? r[colIndex] : null; });
    var nums = [], counts = {}, order = [], blanks = 0;
    values.forEach(function (v) {
      var t = text(v);
      if (t === '') { blanks++; return; }
      if (!Object.prototype.hasOwnProperty.call(counts, t)) { counts[t] = 0; order.push(t); }
      counts[t]++;
      var n = toNum(v);
      if (n !== null) nums.push(n);
    });
    var sum = nums.reduce(function (a, b) { return a + b; }, 0);
    var mean = nums.length ? sum / nums.length : null;
    var stdev = null;
    if (nums.length > 1) {
      var sq = nums.reduce(function (a, b) { return a + Math.pow(b - mean, 2); }, 0);
      stdev = Math.sqrt(sq / (nums.length - 1));
    }
    var top = order.map(function (k) { return { value: k, count: counts[k] }; })
      .sort(function (a, b) { return b.count - a.count; }).slice(0, 5);
    return {
      name: colName(p.header, colIndex),
      rows: p.body.length, filled: p.body.length - blanks, blanks: blanks,
      distinct: order.length,
      numeric: nums.length,
      sum: nums.length ? sum : null,
      mean: mean,
      median: median(nums),
      min: nums.length ? Math.min.apply(null, nums) : null,
      max: nums.length ? Math.max.apply(null, nums) : null,
      stdev: stdev,
      top: top
    };
  }

  function allStats(rows, opts) {
    var p = prepare(rows, opts && opts.headerRow);
    var out = [];
    for (var i = 0; i < p.width; i++) out.push(columnStats(rows, i, opts));
    return out;
  }

  /* ---------- تحويل النتايج لجدول قابل للتنزيل ---------- */

  function groupToAoa(res) {
    var head = ['القيمة'].concat(res.aggs.map(function (a) { return AGGS[a]; })).concat(['عدد الصفوف']);
    var rows = [head];
    res.groups.forEach(function (g) {
      rows.push([g.key].concat(res.aggs.map(function (a) { return g[a] === undefined ? null : g[a]; })).concat([g.rows]));
    });
    rows.push(['الإجمالي'].concat(res.aggs.map(function (a) { return res.totals[a] === undefined ? null : res.totals[a]; })).concat([res.totals.rows]));
    return rows;
  }

  function pivotToAoa(res) {
    var head = [res.rowName].concat(res.colKeys).concat(['الإجمالي']);
    var rows = [head];
    res.rowKeys.forEach(function (rk, i) {
      rows.push([rk].concat(res.cells[i]).concat([res.rowTotals[i]]));
    });
    rows.push(['الإجمالي'].concat(res.colTotals).concat([res.grand]));
    return rows;
  }

  function statsToAoa(list) {
    var rows = [['العمود', 'صفوف', 'قيم فاضية', 'قيم مختلفة', 'قيم رقمية', 'مجموع', 'متوسط', 'وسيط', 'أصغر', 'أكبر', 'الانحراف المعياري', 'أكتر 5 قيم تكرارًا']];
    list.forEach(function (s) {
      rows.push([s.name, s.rows, s.blanks, s.distinct, s.numeric, s.sum, s.mean, s.median, s.min, s.max, s.stdev,
        s.top.map(function (t) { return t.value + ' (' + t.count + ')'; }).join(' · ')]);
    });
    return rows;
  }

  var api = {
    toNum: toNum, AGGS: AGGS, aggregate: aggregate,
    groupBy: groupBy, pivotTable: pivotTable,
    columnStats: columnStats, allStats: allStats,
    groupToAoa: groupToAoa, pivotToAoa: pivotToAoa, statsToAoa: statsToAoa
  };

  root.XA = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
/* أدوات إكسل — تحويلات الأعمدة: تقسيم عمود، دمج أعمدة، تصحيح أنواع، توحيد تواريخ. */
(function (root) {
  'use strict';

  var XT = root.XT || (typeof require === 'function' ? require('./core-tools.js') : null);
  var Cleaner = root.Cleaner || (typeof require === 'function' ? require('./core-clean.js') : null);

  function text(v) { return XT.toText(v).replace(/\s+/g, ' ').trim(); }

  function inScope(i, cols) {
    if (!cols || !cols.length) return true;
    return cols.indexOf(i) >= 0;
  }

  /* ---------- تقسيم عمود ---------- */

  function splitColumn(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var col = opts.colIndex || 0;
    var sep = opts.sep === undefined ? ' ' : opts.sep;
    var maxParts = opts.maxParts || 0;
    var dropOriginal = opts.dropOriginal !== false;
    var out = rows.map(function (r) { return (r || []).slice(); });
    var bodyStart = headerRow ? 1 : 0;
    var width = XT.maxWidth(out);

    function parts(v) {
      var t = text(v);
      if (t === '') return [''];
      var list = sep === '' ? t.split('') : t.split(sep).map(function (p) { return p.trim(); });
      if (maxParts > 0 && list.length > maxParts) {
        var head = list.slice(0, maxParts - 1);
        head.push(list.slice(maxParts - 1).join(sep));
        list = head;
      }
      return list;
    }

    var maxCols = 1;
    for (var r = bodyStart; r < out.length; r++) {
      var n = parts(out[r][col]).length;
      if (n > maxCols) maxCols = n;
      if (maxCols >= 8) break;
    }
    maxCols = Math.min(maxCols, maxParts > 0 ? maxParts : 8);

    var header = headerRow ? (out[0] || []) : null;
    var baseName = header ? (text(header[col]) || ('عمود ' + (col + 1))) : ('عمود ' + (col + 1));
    var newNames = [];
    for (var k = 1; k <= maxCols; k++) newNames.push(baseName + ' ' + k);

    var result = out.map(function (row, idx) {
      var cells = row.slice();
      while (cells.length < width) cells.push(null);
      if (headerRow && idx === 0) {
        var h = cells.slice();
        if (dropOriginal) {
          var repl = newNames.slice();
          return h.slice(0, col).concat(repl).concat(h.slice(col + 1));
        }
        return h.slice(0, col + 1).concat(newNames).concat(h.slice(col + 1));
      }
      var p = parts(cells[col]);
      var newCells = [];
      for (var i = 0; i < maxCols; i++) newCells.push(i < p.length ? p[i] : null);
      if (dropOriginal) return cells.slice(0, col).concat(newCells).concat(cells.slice(col + 1));
      return cells.slice(0, col + 1).concat(newCells).concat(cells.slice(col + 1));
    });

    return {
      rows: result,
      report: { columns: maxCols, names: newNames, rows: Math.max(0, rows.length - bodyStart), source: baseName }
    };
  }

  /* ---------- دمج أعمدة ---------- */

  function joinColumns(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var cols = (opts.cols || []).slice().sort(function (a, b) { return a - b; });
    var sep = opts.sep === undefined ? ' ' : opts.sep;
    var dropOriginals = !!opts.dropOriginals;
    var name = opts.name || 'مدموج';
    var out = rows.map(function (r) { return (r || []).slice(); });
    var bodyStart = headerRow ? 1 : 0;
    var joined = 0;

    var result = out.map(function (row, idx) {
      var cells = row.slice();
      var parts = cols.map(function (c) { return text(cells[c]); }).filter(function (v) { return v !== ''; });
      var value = parts.join(sep);
      if (idx >= bodyStart && value !== '') joined++;
      if (headerRow && idx === 0) {
        cells.push(name);
        return cells;
      }
      cells.push(value === '' ? null : value);
      return cells;
    });

    if (dropOriginals) {
      result = result.map(function (row) {
        var kept = [];
        row.forEach(function (v, i) {
          if (cols.indexOf(i) < 0) kept.push(v);
        });
        return kept;
      });
    }

    return { rows: result, report: { joined: joined, columns: cols.length, name: name } };
  }

  /* ---------- تصحيح أنواع البيانات ---------- */

  function fixTypes(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var cols = opts.cols || null;
    var doNumbers = opts.numbers !== false;
    var doDates = opts.dates !== false;
    var dateFormat = opts.dateFormat || 'iso';
    var bodyStart = headerRow ? 1 : 0;
    var report = { numbers: 0, dates: 0, skippedNumbers: 0, skippedDates: 0, perColumn: {} };

    var out = rows.map(function (row, idx) {
      return (row || []).map(function (v, i) {
        if (idx < bodyStart) return v;
        if (!inScope(i, cols)) return v;
        if (typeof v !== 'string') return v;
        var t = v.trim();
        if (t === '') return v;
        var num = doNumbers ? Cleaner.numberFromText(t) : { skip: 'off' };
        if (num && !num.skip) {
          report.numbers++;
          report.perColumn[i] = (report.perColumn[i] || 0) + 1;
          return num.value;
        }
        if (num && (num.skip === 'leadingZero' || num.skip === 'tooLong')) report.skippedNumbers++;
        if (doDates) {
          var p = Cleaner.partsFromText(t, true);
          if (p) {
            report.dates++;
            report.perColumn[i] = (report.perColumn[i] || 0) + 1;
            return Cleaner.formatParts(p, dateFormat);
          }
        }
        return v;
      });
    });

    return { rows: out, report: report };
  }

  /* ---------- توحيد التواريخ ---------- */

  function normalizeDates(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var cols = opts.cols || null;
    var format = opts.format || 'iso';
    var bodyStart = headerRow ? 1 : 0;
    var changed = 0, bad = 0, examples = [];

    var out = rows.map(function (row, idx) {
      return (row || []).map(function (v, i) {
        if (idx < bodyStart || !inScope(i, cols)) return v;
        var before = null, parts = null;
        if (XT.isDateObj(v)) { parts = v.__date; before = Cleaner.formatParts(parts, 'iso'); }
        else if (typeof v === 'string' && v.trim() !== '') {
          parts = Cleaner.partsFromText(v, true);
          before = v;
          if (!parts) return v;
        } else {
          return v;
        }
        var after = Cleaner.formatParts(parts, format);
        if (after !== before) {
          changed++;
          if (examples.length < 4) examples.push({ before: before, after: after });
        }
        return after;
      });
    });

    return { rows: out, report: { changed: changed, examples: examples, bad: bad } };
  }

  var api = { splitColumn: splitColumn, joinColumns: joinColumns, fixTypes: fixTypes, normalizeDates: normalizeDates };
  root.XTR = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
/* أدوات إكسل — تصفية وفرز، بديل VLOOKUP، عدّ التكرار، لوحة مؤشرات، تنسيق شرطي، ملخص. */
(function (root) {
  'use strict';

  var XT = root.XT || (typeof require === 'function' ? require('./core-tools.js') : null);
  var XA = root.XA || (typeof require === 'function' ? require('./core-analysis.js') : null);

  var OPS = {
    eq: 'يساوي', neq: 'لا يساوي', contains: 'يحتوي', notContains: 'ما يحتويش',
    gt: 'أكبر من', lt: 'أصغر من', gte: 'أكبر أو يساوي', lte: 'أصغر أو يساوي',
    blank: 'فاضي', notBlank: 'مش فاضي'
  };

  function text(v) { return XT.toText(v).replace(/\s+/g, ' ').trim(); }

  function test(v, op, target) {
    var s = text(v);
    var n = XA.toNum(v);
    var t = target === undefined || target === null ? '' : String(target).trim();
    var tn = XA.toNum(t);
    switch (op) {
      case 'eq': return s !== '' && (n !== null && tn !== null ? n === tn : s === t);
      case 'neq': return s !== '' && !(n !== null && tn !== null ? n === tn : s === t);
      case 'contains': return t !== '' && s.indexOf(t) >= 0;
      case 'notContains': return t !== '' && s.indexOf(t) < 0;
      case 'gt': return n !== null && tn !== null && n > tn;
      case 'lt': return n !== null && tn !== null && n < tn;
      case 'gte': return n !== null && tn !== null && n >= tn;
      case 'lte': return n !== null && tn !== null && n <= tn;
      case 'blank': return s === '';
      case 'notBlank': return s !== '';
      default: return true;
    }
  }

  /* ---------- تصفية وفرز ---------- */

  function filterSort(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var header = headerRow ? (rows[0] || []) : null;
    var body = headerRow ? rows.slice(1) : rows.slice();
    var filters = (opts.filters || []).filter(function (f) { return f && f.col !== null && f.col !== undefined; });
    var kept = body.filter(function (r) {
      return filters.every(function (f) { return test(r[f.col], f.op, f.value); });
    });
    var sort = opts.sort;
    if (sort && sort.col !== null && sort.col !== undefined) {
      var dir = sort.dir === 'desc' ? -1 : 1;
      kept.sort(function (a, b) {
        var av = a[sort.col], bv = b[sort.col];
        var an = XA.toNum(av), bn = XA.toNum(bv);
        var cmp;
        if (an !== null && bn !== null) cmp = an - bn;
        else cmp = text(av).localeCompare(text(bv), 'ar');
        return cmp * dir;
      });
    }
    return {
      rows: (header ? [header] : []).concat(kept),
      report: { before: body.length, after: kept.length, filters: filters.length, sorted: !!sort }
    };
  }

  /* ---------- بديل VLOOKUP ---------- */

  function lookupRows(mainRows, lookupRowsIn, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var mainHeader = headerRow ? (mainRows[0] || []) : null;
    var mainBody = headerRow ? mainRows.slice(1) : mainRows.slice();
    var lookHeader = headerRow ? (lookupRowsIn[0] || []) : null;
    var lookBody = headerRow ? lookupRowsIn.slice(1) : lookupRowsIn.slice();
    var map = {}, matched = 0, missing = 0, dups = 0;
    lookBody.forEach(function (r) {
      var k = text(r[opts.lookupKey]);
      if (k === '') return;
      if (Object.prototype.hasOwnProperty.call(map, k)) { dups++; return; }
      map[k] = r;
    });
    var name = opts.newName || (lookHeader && text(lookHeader[opts.lookupValue])) || 'قيمة من الجدول';
    var out = mainBody.map(function (r) {
      var k = text(r[opts.mainKey]);
      var hit = map[k];
      if (hit) matched++; else missing++;
      return (r || []).concat([hit ? hit[opts.lookupValue] : null]);
    });
    var header = (mainHeader || []).concat([name]);
    return {
      rows: [header].concat(out),
      report: { matched: matched, missing: missing, duplicateKeys: dups, column: name, rows: mainBody.length }
    };
  }

  /* ---------- عدّ التكرار ---------- */

  function freqTable(rows, colIndex, opts) {
    opts = opts || {};
    var p = { headerRow: opts.headerRow !== false };
    var g = XA.groupBy(rows, { keyIndex: colIndex, valueIndex: null, aggs: ['count'], headerRow: p.headerRow });
    var total = g.totals.rows || 1;
    return {
      column: g.keyName,
      total: g.totals.rows,
      items: g.groups.map(function (x) { return { value: x.key, count: x.count, pct: x.count / total * 100 }; }),
      distinct: g.groups.length
    };
  }

  /* ---------- لوحة مؤشرات ---------- */

  function dashboard(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var stats = XA.columnStats(rows, opts.valueIndex, { headerRow: headerRow });
    var g = XA.groupBy(rows, { keyIndex: opts.catIndex, valueIndex: opts.valueIndex, aggs: ['sum', 'count'], headerRow: headerRow });
    var top = g.groups.slice(0, 5);
    return {
      rows: stats.rows, columns: XT.maxWidth(rows),
      valueName: stats.name, catName: g.keyName,
      sum: stats.sum, mean: stats.mean, max: stats.max, min: stats.min, blanks: stats.blanks, distinct: stats.distinct,
      groups: g.groups, top: top, groupsCount: g.groups.length
    };
  }

  /* ---------- تنسيق شرطي ---------- */

  function condRows(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var header = headerRow ? (rows[0] || []).slice() : null;
    var body = headerRow ? rows.slice(1) : rows.slice();
    var col = opts.col, op = opts.op, val = opts.value;
    var label = opts.label || 'تمييز';
    var hits = 0;
    var out = body.map(function (r) {
      var hit = test(r[col], op, val);
      if (hit) hits++;
      return (r || []).concat([hit ? '✔' : '']);
    });
    return {
      rows: (header ? [header.concat([label])] : []).concat(out),
      flags: out.map(function (r) { return r[r.length - 1] === '✔'; }),
      report: { hits: hits, total: body.length, column: label }
    };
  }

  /* ---------- ملخص تلقائي ---------- */

  function summary(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var stats = XA.allStats(rows, { headerRow: headerRow });
    var numeric = stats.filter(function (s) { return s.numeric > 0; });
    var textCols = stats.filter(function (s) { return s.numeric === 0 && s.distinct > 0; });
    var lines = [];
    lines.push('عدد الصفوف: ' + (rows.length - (headerRow ? 1 : 0)) + ' — عدد الأعمدة: ' + XT.maxWidth(rows) + '.');
    if (numeric.length) {
      lines.push('أعمدة رقمية: ' + numeric.length + ' — ' + numeric.map(function (s) { return s.name; }).join('، ') + '.');
      numeric.slice(0, 3).forEach(function (s) {
        lines.push('• ' + s.name + ': مجموع ' + fmt(s.sum) + '، متوسط ' + fmt(s.mean) + '، أصغر ' + fmt(s.min) + '، أكبر ' + fmt(s.max) + '.');
      });
    }
    if (textCols.length) {
      lines.push('أعمدة نصية: ' + textCols.map(function (s) { return s.name + ' (قيم مختلفة: ' + s.distinct + ')'; }).join('، ') + '.');
    }
    var blanks = stats.reduce(function (a, s) { return a + s.blanks; }, 0);
    lines.push('خلايا فاضية: ' + blanks + '.');
    var most = textCols.slice().sort(function (a, b) { return b.distinct - a.distinct; })[0];
    if (most && most.top.length) {
      lines.push('أكتر قيمة تكرارًا في «' + most.name + '»: ' + most.top[0].value + ' (' + most.top[0].count + ' مرة).');
    }
    return { text: lines.join('\n'), lines: lines, stats: stats };
  }

  function fmt(n) {
    if (n === null || n === undefined) return '—';
    return Math.abs(n) >= 1000 ? Number(n.toFixed(0)).toLocaleString('en-US') : String(Number(n.toFixed(2)));
  }

  var api = {
    OPS: OPS, test: test, filterSort: filterSort, lookupRows: lookupRows, freqTable: freqTable,
    dashboard: dashboard, condRows: condRows, summary: summary
  };
  root.XE = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
/* أدوات إكسل — نصوص عربية: تنظيف، همزات وتاء مربوطة، ترميز مشوّه، فصل الأسماء، تشكيل. */
(function (root) {
  'use strict';

  var XT = root.XT || (typeof require === 'function' ? require('./core-tools.js') : null);

  var TASHKEEL = /[\u064B-\u0652\u0670\u0640]/g;      // تشكيل + تطويل
  var INVISIBLE = /[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g;

  function text(v) { return XT.toText(v); }

  function inScope(i, cols) { return !cols || !cols.length || cols.indexOf(i) >= 0; }

  function mapCells(rows, cols, headerRow, fn) {
    var start = headerRow === false ? 0 : 1;
    var counts = { changed: 0, cells: 0 };
    var out = rows.map(function (r, idx) {
      return (r || []).map(function (v, i) {
        if (idx < start || !inScope(i, cols)) return v;
        if (typeof v !== 'string') return v;
        counts.cells++;
        var after = fn(v);
        if (after !== v) counts.changed++;
        return after;
      });
    });
    return { rows: out, report: counts };
  }

  /* ---------- تنظيف النص ---------- */

  function cleanText(rows, opts) {
    opts = opts || {};
    var doSpaces = opts.spaces !== false;
    var doInvisible = opts.invisible !== false;
    var doTatweel = opts.tatweel !== false;
    var doDigits = opts.digits !== false;
    var res = mapCells(rows, opts.cols, opts.headerRow, function (s) {
      var t = s;
      if (doInvisible) t = t.replace(INVISIBLE, '');
      if (doTatweel) t = t.replace(/\u0640/g, '');
      if (doSpaces) t = t.replace(/[\s\u00A0]+/g, ' ').trim();
      if (doDigits) t = t.replace(/[\u0660-\u0669]/g, function (d) { return String(d.charCodeAt(0) - 0x0660); })
        .replace(/[\u06F0-\u06F9]/g, function (d) { return String(d.charCodeAt(0) - 0x06F0); });
      return t;
    });
    return res;
  }

  /* ---------- همزات وتاء مربوطة ---------- */

  function unifyLetters(rows, opts) {
    opts = opts || {};
    var res = mapCells(rows, opts.cols, opts.headerRow, function (s) {
      var t = s;
      if (opts.alef !== false) t = t.replace(/[\u0623\u0625\u0622]/g, '\u0627');
      if (opts.ya) t = t.replace(/\u0649/g, '\u064A');
      if (opts.ta) t = t.replace(/\u0629/g, '\u0647');
      return t;
    });
    return res;
  }

  /* ---------- ترميز مشوّه ---------- */

  function looksMojibake(s) {
    if (!/[\u00C2-\u00F4\u00D8\u00D9\u00DA]/.test(s)) return false;
    return /(\u00D8|\u00D9|\u00C3|\u00E2\u20AC)/.test(s);
  }

  var CP1252 = (function () {
    var specials = {
      0x20AC: 0x80, 0x201A: 0x82, 0x0192: 0x83, 0x201E: 0x84, 0x2026: 0x85, 0x2020: 0x86, 0x2021: 0x87,
      0x02C6: 0x88, 0x2030: 0x89, 0x0160: 0x8A, 0x2039: 0x8B, 0x0152: 0x8C, 0x017D: 0x8E, 0x2018: 0x91,
      0x2019: 0x92, 0x201C: 0x93, 0x201D: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97, 0x02DC: 0x98,
      0x2122: 0x99, 0x0161: 0x9A, 0x203A: 0x9B, 0x0153: 0x9C, 0x017E: 0x9E, 0x0178: 0x9F
    };
    return specials;
  })();

  function toBytes(s) {
    var bytes = new Uint8Array(s.length);
    for (var i = 0; i < s.length; i++) {
      var c = s.charCodeAt(i);
      if (c < 256) { bytes[i] = c; continue; }
      if (CP1252[c] !== undefined) { bytes[i] = CP1252[c]; continue; }
      return null;
    }
    return bytes;
  }

  function fixMojibakeText(s) {
    var bytes = toBytes(s);
    if (!bytes) return s;
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    } catch (e) {
      return s;
    }
  }

  function fixMojibake(rows, opts) {
    opts = opts || {};
    var fixed = 0, candidates = 0;
    var out = rows.map(function (r) {
      return (r || []).map(function (v, i) {
        if (!inScope(i, opts.cols)) return v;
        if (typeof v !== 'string' || v === '') return v;
        if (!looksMojibake(v)) return v;
        candidates++;
        var after = fixMojibakeText(v);
        if (after !== v) { fixed++; return after; }
        return v;
      });
    });
    return { rows: out, report: { fixed: fixed, candidates: candidates } };
  }

  /* ---------- فصل الاسم ---------- */

  function splitNames(rows, opts) {
    opts = opts || {};
    var col = opts.colIndex || 0;
    var keep = opts.keepOriginal !== false;
    var headerRow = opts.headerRow !== false;
    var start = headerRow ? 1 : 0;
    var width = XT.maxWidth(rows);
    var out = rows.map(function (r, idx) {
      var cells = (r || []).slice();
      while (cells.length < width) cells.push(null);
      if (headerRow && idx === 0) {
        var h = cells.slice();
        var base = XT.toText(h[col]).trim() || 'الاسم';
        var names = [base + ' 1', base + ' 2', base + ' 3'];
        return keep ? h.slice(0, col + 1).concat(names).concat(h.slice(col + 1))
          : h.slice(0, col).concat(names).concat(h.slice(col + 1));
      }
      var parts = XT.toText(cells[col]).replace(/\s+/g, ' ').trim().split(' ').filter(function (p) { return p !== ''; });
      var first = parts[0] || null;
      var last = parts.length > 1 ? parts[parts.length - 1] : null;
      var middle = parts.length > 2 ? parts.slice(1, -1).join(' ') : null;
      var add = [first, middle, last];
      return keep ? cells.slice(0, col + 1).concat(add).concat(cells.slice(col + 1))
        : cells.slice(0, col).concat(add).concat(cells.slice(col + 1));
    });
    return { rows: out, report: { column: XT.toText((rows[0] || [])[col]).trim() || ('عمود ' + (col + 1)), rows: Math.max(0, rows.length - start) } };
  }

  /* ---------- إزالة التشكيل ---------- */

  function removeTashkeel(rows, opts) {
    opts = opts || {};
    var withTatweel = !!opts.tatweel;
    var res = mapCells(rows, opts.cols, opts.headerRow, function (s) {
      return withTatweel ? s.replace(TASHKEEL, '') : s.replace(/[\u064B-\u0652\u0670]/g, '');
    });
    return res;
  }

  var api = {
    cleanText: cleanText, unifyLetters: unifyLetters, fixMojibake: fixMojibake,
    splitNames: splitNames, removeTashkeel: removeTashkeel,
    looksMojibake: looksMojibake, fixMojibakeText: fixMojibakeText
  };
  root.XTX = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
/* أدوات إكسل — صفوف وأعمدة: قلب الجدول، فك الأعمدة المتداخلة، تعبئة/دمج الخلايا، تقسيم خلية لصفوف. */
(function (root) {
  'use strict';

  var XT = root.XT || (typeof require === 'function' ? require('./core-tools.js') : null);

  function text(v) { return XT.toText(v); }
  function isBlank(v) { return v === null || v === undefined || text(v).trim() === ''; }

  function colNames(rows, width) {
    var header = rows[0] || [];
    var names = [];
    for (var i = 0; i < width; i++) {
      names.push(text(header[i]).replace(/\s+/g, ' ').trim() || ('عمود ' + (i + 1)));
    }
    return names;
  }

  /* ---------- 1) قلب الجدول: صفوف ↔ أعمدة ---------- */

  function transpose(rows, opts) {
    opts = opts || {};
    var width = XT.maxWidth(rows);
    var height = rows.length;
    var out = [];
    for (var c = 0; c < width; c++) {
      var line = [];
      for (var r = 0; r < height; r++) {
        var row = rows[r] || [];
        line.push(row[c] === undefined ? null : row[c]);
      }
      out.push(line);
    }
    return { rows: out, report: { fromRows: height, fromCols: width, toRows: width, toCols: height } };
  }

  /* ---------- 2) فك الجدول المتداخل: أعمدة → عمودين ---------- */

  function unpivot(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var width = XT.maxWidth(rows);
    var names = colNames(rows, width);
    var ids = (opts.idCols || []).filter(function (i) { return i >= 0 && i < width; });
    if (!ids.length) ids = [0];
    var valueCols = [];
    for (var i = 0; i < width; i++) if (ids.indexOf(i) < 0) valueCols.push(i);

    var dimName = opts.dimName || 'البُعد';
    var valName = opts.valName || 'القيمة';
    var dropBlanks = opts.dropBlanks !== false;
    var start = headerRow ? 1 : 0;

    var head = ids.map(function (i) { return names[i]; }).concat([dimName, valName]);
    var out = [head];
    var emitted = 0, skipped = 0;

    for (var r = start; r < rows.length; r++) {
      var row = rows[r] || [];
      for (var k = 0; k < valueCols.length; k++) {
        var ci = valueCols[k];
        var v = row[ci];
        if (dropBlanks && isBlank(v)) { skipped++; continue; }
        var line = ids.map(function (i) { return row[i] === undefined ? null : row[i]; });
        line.push(names[ci]);
        line.push(v === undefined ? null : v);
        out.push(line);
        emitted++;
      }
    }
    return {
      rows: out,
      report: { idCols: ids.length, valueCols: valueCols.length, inputRows: Math.max(0, rows.length - start), outputRows: emitted, skipped: skipped }
    };
  }

  /* ---------- 3) تعبئة/دمج الخلايا ---------- */

  function fillDown(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var width = XT.maxWidth(rows);
    var cols = (opts.cols || []).filter(function (i) { return i >= 0 && i < width; });
    if (!cols.length) cols = [0];
    var start = headerRow ? 1 : 0;
    var out = rows.map(function (r) { return (r || []).slice(); });
    var filled = 0, groups = 0;

    cols.forEach(function (ci) {
      var last = null;
      var started = false;
      for (var r = start; r < out.length; r++) {
        var row = out[r];
        while (row.length <= ci) row.push(null);
        if (isBlank(row[ci])) {
          if (started && last !== null) { row[ci] = last; filled++; }
        } else {
          if (!started) groups++;
          started = true;
          last = row[ci];
        }
      }
    });
    return { rows: out, report: { filled: filled, groups: groups, cols: cols.length } };
  }

  function joinCells(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var width = XT.maxWidth(rows);
    var cols = (opts.cols || []).filter(function (i) { return i >= 0 && i < width; });
    if (!cols.length) cols = [0];
    var sep = opts.sep === undefined ? ' ' : opts.sep;
    var skipBlanks = opts.skipBlanks !== false;
    var name = opts.newName || 'مدمج';
    var start = headerRow ? 1 : 0;
    var joined = 0;

    var out = rows.map(function (r, idx) {
      var row = (r || []).slice();
      if (idx < start) { row.push(name); return row; }
      var parts = [];
      cols.forEach(function (ci) {
        var v = text(row[ci]);
        if (skipBlanks && !v.trim()) return;
        parts.push(v);
      });
      if (parts.length) joined++;
      row.push(parts.join(sep));
      return row;
    });
    return { rows: out, report: { joined: joined, cols: cols.length, newName: name } };
  }

  /* ---------- 4) تقسيم خلية لأكتر من صف ---------- */

  function splitCellToRows(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var width = XT.maxWidth(rows);
    var ci = +opts.col || 0;
    if (ci < 0 || ci >= width) ci = 0;
    var seps = opts.seps || ',،;؛/|';
    var trim = opts.trim !== false;
    var keepEmpty = !!opts.keepEmpty;
    var start = headerRow ? 1 : 0;
    var out = [];
    if (headerRow && rows.length) out.push((rows[0] || []).slice());
    var inRows = 0, outRows = 0, splits = 0;

    for (var r = start; r < rows.length; r++) {
      var row = (rows[r] || []).slice();
      while (row.length < width) row.push(null);
      var raw = text(row[ci]);
      var re = new RegExp('[' + seps.replace(/[\\\]\[\^-]/g, '\\$&') + ']');
      var parts = raw.split(re);
      if (trim) parts = parts.map(function (p) { return p.trim(); });
      if (!keepEmpty) parts = parts.filter(function (p) { return p !== ''; });
      if (!parts.length) parts = [''];
      inRows++;
      if (parts.length > 1) splits++;
      for (var k = 0; k < parts.length; k++) {
        var copy = row.slice();
        copy[ci] = parts[k];
        out.push(copy);
        outRows++;
      }
    }
    return { rows: out, report: { column: colNames(rows, width)[ci], inputRows: inRows, outputRows: outRows, splitRows: splits } };
  }

  var api = {
    transpose: transpose, unpivot: unpivot, fillDown: fillDown,
    joinCells: joinCells, splitCellToRows: splitCellToRows
  };
  root.XTRW = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
/* أدوات إكسل — صيغ ومعادلات: مولّد معادلات، تحويل المعادلات لقيم، شرح معادلة بالعربي. */
(function (root) {
  'use strict';

  var XT = root.XT || (typeof require === 'function' ? require('./core-tools.js') : null);

  function text(v) { return XT.toText(v); }
  function colLetter(i) {
    var s = '';
    i = i + 1;
    while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }
  function q(sheet) {
    var n = text(sheet);
    return /^[A-Za-z0-9_\u0621-\u064A]+$/.test(n) ? n : "'" + n.replace(/'/g, "''") + "'";
  }

  /* ---------- 1) مولّد المعادلات ---------- */

  var KINDS = {
    vlookup: {
      name: 'VLOOKUP — دوّر على قيمة وهات حاجة من صفها',
      fields: ['valueCol', 'lookupSheet', 'keyCol', 'returnCol', 'lastRow'],
      build: function (s) {
        var r = s.row || 2;
        return '=VLOOKUP(' + s.valueRef + ',' + s.lookupRef + ',' + s.returnIdx + ',FALSE)';
      }
    },
    sumif: {
      name: 'SUMIF — اجمع بشرط',
      fields: ['criteriaCol', 'sumCol', 'criteria', 'lastRow']
    },
    countif: {
      name: 'COUNTIF — عدّ بشرط',
      fields: ['criteriaCol', 'criteria', 'lastRow']
    },
    indexmatch: {
      name: 'INDEX + MATCH — بديل VLOOKUP',
      fields: ['valueCol', 'lookupSheet', 'keyCol', 'returnCol', 'lastRow']
    },
    ifthen: {
      name: 'IF — لو الشرط صح',
      fields: ['testCol', 'op', 'value', 'thenText', 'elseText']
    }
  };

  function buildFormula(kind, o) {
    o = o || {};
    var row = o.row || 2;
    var lastRow = Math.max(row + 1, +o.lastRow || 100);
    var sheet = o.sheet || 'الشيت';
    var col = function (i) { return colLetter(+i || 0); };
    var range = function (i) { return '$' + col(i) + '$' + row + ':$' + col(i) + '$' + lastRow; };
    var cell = function (i) { return '$' + col(i) + row; };
    var lit = function (v) { return '"' + text(v).replace(/"/g, '""') + '"'; };

    if (kind === 'vlookup') {
      var vf = 'VLOOKUP(' + cell(o.valueCol) + ',' + q(sheet) + '!$' + col(o.keyCol) + '$' + row + ':$' + col(o.returnCol) + '$' + lastRow + ',' + (+o.returnCol - +o.keyCol + 1) + ',FALSE)';
      return {
        formula: '=' + vf,
        what: 'بتدوّر على قيمة ' + cell(o.valueCol) + ' جوه عمود ' + col(o.keyCol) + ' في شيت «' + sheet + '»، وتجيب اللي في نفس الصف من عمود ' + col(o.returnCol) + '.',
        note: 'لو مالقاش القيمة بيرجع #N/A. اكتبها في الصف ' + row + ' واسحبها لتحت.'
      };
    }
    if (kind === 'sumif') {
      return {
        formula: '=SUMIF(' + range(o.criteriaCol) + ',' + lit(o.criteria) + ',' + range(o.sumCol) + ')',
        what: 'بتجمع كل اللي في عمود ' + col(o.sumCol) + ' بس في الصفوف اللي عمود ' + col(o.criteriaCol) + ' فيها «' + text(o.criteria) + '».',
        note: 'لو عايز أكتر من شرط استخدم SUMIFS.'
      };
    }
    if (kind === 'countif') {
      return {
        formula: '=COUNTIF(' + range(o.criteriaCol) + ',' + lit(o.criteria) + ')',
        what: 'بتعدّ الصفوف اللي في عمود ' + col(o.criteriaCol) + ' فيها «' + text(o.criteria) + '».',
        note: 'لو عايز تعدّ خلايا فاضية استخدم ""، ولو عايز «أكبر من 100» اكتب ">100".'
      };
    }
    if (kind === 'indexmatch') {
      return {
        formula: '=INDEX(' + q(sheet) + '!$' + col(o.returnCol) + '$' + row + ':$' + col(o.returnCol) + '$' + lastRow + ',MATCH(' + cell(o.valueCol) + ',' + q(sheet) + '!$' + col(o.keyCol) + '$' + row + ':$' + col(o.keyCol) + '$' + lastRow + ',0))',
        what: 'بتلاقي مكان قيمة ' + cell(o.valueCol) + ' في عمود ' + col(o.keyCol) + '، وترجّع اللي في نفس الصف من عمود ' + col(o.returnCol) + ' — بتشتغل حتى لو عمود البحث مش أول عمود.',
        note: 'أسرع من VLOOKUP في الملفات الكبيرة، ومش بتتأثر لو زوّدت أعمدة.'
      };
    }
    if (kind === 'ifthen') {
      var op = o.op || '>=';
      var val = text(o.value || '0');
      var numeric = /^-?\d+(\.\d+)?$/.test(val);
      return {
        formula: '=IF(' + cell(o.testCol) + op + (numeric ? val : lit(val)) + ',' + lit(o.thenText || 'تمام') + ',' + lit(o.elseText || 'لأ') + ')',
        what: 'بتقول: لو ' + cell(o.testCol) + ' ' + op + ' ' + val + ' اكتب «' + text(o.thenText || 'تمام') + '»، غير كده اكتب «' + text(o.elseText || 'لأ') + '».',
        note: 'ممكن تحط معادلة تانية مكان النص، زي SUM أو VLOOKUP.'
      };
    }
    return null;
  }

  /* ---------- 2) تحويل المعادلات لقيم ---------- */

  function scanFormulas(wb) {
    var total = 0, missing = 0, sheets = [];
    (wb.SheetNames || []).forEach(function (nm) {
      var ws = wb.Sheets[nm];
      var count = 0;
      Object.keys(ws || {}).forEach(function (addr) {
        if (addr.charAt(0) === '!') return;
        var c = ws[addr];
        if (c && c.f) {
          count++; total++;
          if (c.v === undefined || c.v === null) missing++;
        }
      });
      if (count) sheets.push({ name: nm, count: count });
    });
    return { total: total, missing: missing, sheets: sheets };
  }

  function formulasToValues(parsed) {
    var wb = parsed.wb;
    var scan = scanFormulas(wb);
    var sheets = (parsed.sheets || []).map(function (s) {
      return { name: s.name, rows: s.rows.map(function (r) { return (r || []).slice(); }) };
    });
    return { sheets: sheets, report: scan };
  }

  /* ---------- 3) شرح معادلة ---------- */

  var FUNCS = {
    SUM: 'جمع الأرقام', SUMIF: 'جمع بشرط واحد', SUMIFS: 'جمع بأكتر من شرط',
    AVERAGE: 'المتوسط', AVERAGEIF: 'متوسط بشرط', COUNT: 'عدّ الخلايا اللي فيها أرقام',
    COUNTA: 'عدّ الخلايا اللي مش فاضية', COUNTIF: 'عدّ بشرط', COUNTIFS: 'عدّ بأكتر من شرط',
    MAX: 'أكبر قيمة', MIN: 'أصغر قيمة', MEDIAN: 'الوسيط', LARGE: 'تاني أكبر قيمة وأخواتها',
    IF: 'لو الشرط صح اعمل حاجة، غير كده اعمل حاجة تانية', IFERROR: 'لو حصل خطأ اعرض بديل',
    IFNA: 'لو مفيش نتيجة اعرض بديل', AND: 'كل الشروط لازم تتحقق', OR: 'أي شرط يتحقق يكفي',
    NOT: 'يعكس الشرط', VLOOKUP: 'دوّر في أول عمود وهات قيمة من نفس الصف',
    HLOOKUP: 'نفس VLOOKUP بس بالعرض', XLOOKUP: 'دوّر وهات من أي اتجاه (إصدارات جديدة)',
    INDEX: 'هات الخلية اللي في ترتيب معين من نطاق', MATCH: 'هات ترتيب قيمة جوه نطاق',
    ROUND: 'تقريب لعدد منازل', ROUNDUP: 'تقريب لفوق', ROUNDDOWN: 'تقريب لتحت',
    INT: 'الجزء الصحيح من الرقم', ABS: 'القيمة المطلقة من غير سالب',
    TEXT: 'تحويل الرقم لنص بشكل معين', VALUE: 'تحويل النص لرقم',
    LEFT: 'أول حروف من الشمال', RIGHT: 'آخر حروف من اليمين', MID: 'حروف من النص في نصه',
    LEN: 'عدد حروف النص', TRIM: 'شيل المسافات الزايدة', UPPER: 'حروف كابيتال',
    LOWER: 'حروف سمول', PROPER: 'أول حرف من كل كلمة كابيتال',
    CONCAT: 'لزق نصوص', CONCATENATE: 'لزق نصوص', TEXTJOIN: 'لزق نصوص بفاصل',
    SUBSTITUTE: 'استبدل نص بنص', REPLACE: 'استبدل حروف في مكان معين',
    TODAY: 'تاريخ النهاردة', NOW: 'التاريخ والوقت دلوقتي', DATE: 'تكوين تاريخ من سنة وشهر ويوم',
    YEAR: 'السنة', MONTH: 'الشهر', DAY: 'اليوم', DATEDIF: 'الفرق بين تاريخين',
    EOMONTH: 'آخر يوم في الشهر', NETWORKDAYS: 'عدد أيام العمل',
    SUMPRODUCT: 'ضرب صفوف في صفوف وجمع الناتج', UNIQUE: 'القيم الفريدة بس',
    FILTER: 'صفوف مطابقة لشرط', SORT: 'ترتيب النتائج', SEQUENCE: 'أرقام متسلسلة',
    HSTACK: 'لزق نطاقات بالعرض', VSTACK: 'لزق نطاقات بالطول', LET: 'تسمية قيم جوه المعادلة'
  };

  function explainRange(tok) {
    var m = tok.replace(/\$/g, '').match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
    if (!m) return null;
    return 'نطاق من ' + m[1].toUpperCase() + m[2] + ' لـ ' + m[3].toUpperCase() + m[4];
  }

  function explainCell(tok) {
    var m = tok.replace(/\$/g, '').match(/^([A-Z]+)(\d+)$/i);
    if (!m) return null;
    return 'خلية ' + m[1].toUpperCase() + m[2];
  }

  function explainFormula(input) {
    var raw = text(input).trim();
    var f = raw.replace(/^=/, '');
    if (!f) return { parts: [], summary: '', functions: [], error: 'اكتب معادلة الأول.' };
    if (f.charAt(0) === '=') f = f.slice(1);

    var funcs = [];
    var reFn = /([A-Z][A-Z0-9._]*)\s*\(/gi, m;
    while ((m = reFn.exec(f))) {
      var nm = m[1].toUpperCase();
      if (funcs.indexOf(nm) < 0) funcs.push(nm);
    }

    var parts = [];
    var reTok = /("[^"]*"|'[^']*'!|[A-Z]{1,3}\d+(?::[A-Z]{1,3}\d+)?|\$[A-Z]{1,3}\$\d+(?::\$[A-Z]{1,3}\$\d+)?|\d+(?:\.\d+)?|<>|>=|<=|[-+*\/^&<>=%])/g;
    var seen = {};
    while ((m = reTok.exec(f))) {
      var tok = m[1];
      if (seen[tok]) continue;
      seen[tok] = 1;
      var label = null, kind = 'other';
      if (tok.charAt(0) === '"') { label = 'نص ثابت: ' + tok.slice(1, -1); kind = 'text'; }
      else if (/!$/.test(tok)) { label = 'اسم شيت'; kind = 'sheet'; }
      else if (explainRange(tok)) { label = explainRange(tok); kind = 'range'; }
      else if (explainCell(tok)) { label = explainCell(tok); kind = 'cell'; }
      else if (/^\d/.test(tok)) { label = 'رقم ' + tok; kind = 'number'; }
      else if (/^(<>|>=|<=|[-+*\/^&<>=%])$/.test(tok)) {
        var ops = { '<>': 'مش يساوي', '>=': 'أكبر من أو يساوي', '<=': 'أصغر من أو يساوي', '-': 'ناقص', '+': 'زائد', '*': 'ضرب', '/': 'قسمة', '^': 'أس', '&': 'لزق نصوص', '<': 'أصغر من', '>': 'أكبر من', '=': 'يساوي', '%': 'نسبة مئوية' };
        label = 'علامة ' + tok + ' = ' + ops[tok]; kind = 'op';
      }
      if (label) parts.push({ token: tok, kind: kind, label: label });
    }

    var funcParts = funcs.map(function (nm) {
      return { token: nm, kind: 'func', label: FUNCS[nm] || 'دالة' };
    });

    var summary = '';
    if (funcs.length) {
      summary = 'المعادلة بتستخدم ' + funcs.length + ' دالة: ' + funcs.map(function (nm) { return nm + ' (' + (FUNCS[nm] || 'دالة') + ')'; }).join('، ') + '.';
      var ranges = parts.filter(function (p) { return p.kind === 'range'; }).map(function (p) { return p.label; });
      if (ranges.length) summary += ' وبتشتغل على ' + ranges.join('، ') + '.';
    } else {
      summary = 'دي معادلة حسابية بسيطة من غير دوال.';
    }

    var errs = [];
    var opens = (f.match(/\(/g) || []).length, closes = (f.match(/\)/g) || []).length;
    if (opens !== closes) errs.push('عدد الأقواس مش متساوي (' + opens + ' فتح و' + closes + ' قفل) — ده سبب شائع لخطأ المعادلة.');
    if (/[،؛]/.test(f)) errs.push('في فاصلة عربية جوه المعادلة — لازم فاصلة إنجليزيزة (,) أو فاصلة منقوطة (;) حسب إعدادات الإكسل عندك.');
    if (funcs.length && funcs.some(function (nm) { return !FUNCS[nm]; })) {
      errs.push('في دالة مش معروفة هنا: ' + funcs.filter(function (nm) { return !FUNCS[nm]; }).join('، ') + ' — اتأكد من اسمها أو إن نسخة الإكسل عندك بتدعمها.');
    }

    return { parts: funcParts.concat(parts), summary: summary, functions: funcs, warnings: errs };
  }

  var api = {
    KINDS: KINDS, buildFormula: buildFormula, colLetter: colLetter,
    scanFormulas: scanFormulas, formulasToValues: formulasToValues,
    explainFormula: explainFormula, FUNCS: FUNCS
  };
  root.XTFM = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
/* أدوات إكسل — أرقام: تقريب وتنسيق، حاسبة نسبة وتغيّر، تحويل وحدات. */
(function (root) {
  'use strict';

  var XT = root.XT || (typeof require === 'function' ? require('./core-tools.js') : null);
  function text(v) { return XT.toText(v); }

  var AR_DIGITS = /[\u0660-\u0669\u06F0-\u06F9]/g;
  function toEnDigits(s) {
    return s.replace(/[\u0660-\u0669]/g, function (d) { return String(d.charCodeAt(0) - 0x0660); })
      .replace(/[\u06F0-\u06F9]/g, function (d) { return String(d.charCodeAt(0) - 0x06F0); });
  }

  /* نص رقمي أو رقم → رقم، وإلا null */
  function parseNum(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    if (v === null || v === undefined) return null;
    var s = toEnDigits(text(v)).trim();
    if (!s) return null;
    var pct = /%$/.test(s);
    s = s.replace(/%/g, '').replace(/[,\s\u00A0\u066C]/g, '')
      .replace(/[^\d.\-+eE]/g, '');
    if (!s || !/^[-+]?\d*\.?\d+(e[-+]?\d+)?$/i.test(s)) return null;
    var n = parseFloat(s);
    if (!isFinite(n)) return null;
    return pct ? n / 100 : n;
  }

  function roundTo(n, decimals, mode) {
    var d = Math.max(0, Math.min(10, +decimals || 0));
    var f = Math.pow(10, d);
    var x = n * f;
    var r;
    if (mode === 'floor') r = Math.floor(x);
    else if (mode === 'ceil') r = Math.ceil(x);
    else if (mode === 'trunc') r = x < 0 ? Math.ceil(x) : Math.floor(x);
    else r = Math.round(x + (x >= 0 ? 1e-9 : -1e-9));
    return r / f;
  }

  function numberFormat(opts) {
    opts = opts || {};
    var dec = Math.max(0, Math.min(10, +opts.decimals || 0));
    var s = opts.thousands ? '#,##0' : '0';
    if (dec > 0) s += '.' + new Array(dec + 1).join('0');
    if (opts.percentFormat) s += '%';
    return s;
  }

  /* ---------- 1) تقريب وتنسيق ---------- */

  function formatNumbers(rows, opts) {
    opts = opts || {};
    var headerRow = opts.headerRow !== false;
    var width = XT.maxWidth(rows);
    var cols = (opts.cols || []).filter(function (i) { return i >= 0 && i < width; });
    if (!cols.length) cols = [];
    var start = headerRow ? 1 : 0;
    var scale = opts.scale || 'none';
    var out = rows.map(function (r) { return (r || []).slice(); });
    var formats = {};
    var cells = 0, changed = 0, skipped = 0;

    cols.forEach(function (ci) {
      formats[ci] = numberFormat(opts);
      for (var r = start; r < out.length; r++) {
        var row = out[r];
        while (row.length <= ci) row.push(null);
        var n = parseNum(row[ci]);
        if (n === null) { if (!isBlank(row[ci])) skipped++; continue; }
        cells++;
        var v = n;
        if (scale === 'mul100') v = v * 100;
        else if (scale === 'div100') v = v / 100;
        var after = roundTo(v, opts.decimals, opts.mode);
        if (after !== n) changed++;
        row[ci] = after;
      }
    });
    return { rows: out, formats: formats, report: { cells: cells, changed: changed, skipped: skipped, cols: cols.length } };
  }

  function isBlank(v) { return v === null || v === undefined || text(v).trim() === ''; }

  /* ---------- 2) حاسبة نسبة وتغيّر ---------- */

  function percentOf(part, total) {
    var p = parseNum(part), t = parseNum(total);
    if (p === null || t === null) return { error: 'اكتب رقمين صح.' };
    if (t === 0) return { error: 'الإجمالي مش ينفع يكون صفر — القسمة على صفر.' };
    return {
      value: p / t,
      steps: ['النسبة = ' + p + ' ÷ ' + t + ' = ' + (p / t).toFixed(4) + ' = ' + (p / t * 100).toFixed(2) + '%']
    };
  }

  function percentChange(oldV, newV) {
    var a = parseNum(oldV), b = parseNum(newV);
    if (a === null || b === null) return { error: 'اكتب الرقمين صح.' };
    if (a === 0) return { error: 'الرقم القديم صفر — مفيش نسبة تغيّر من صفر.' };
    var ch = (b - a) / Math.abs(a);
    return {
      value: ch,
      steps: [
        'الفرق = ' + b + ' − ' + a + ' = ' + (b - a),
        'نسبة التغيّر = ' + (b - a) + ' ÷ |' + a + '| = ' + (ch * 100).toFixed(2) + '%',
        ch > 0 ? 'ده ارتفاع.' : (ch < 0 ? 'ده انخفاض.' : 'مفيش تغيّر.')
      ]
    };
  }

  function percentAdd(total, pct) {
    var t = parseNum(total), p = parseNum(pct);
    if (t === null || p === null) return { error: 'اكتب الرقمين صح.' };
    var amount = t * p;
    return {
      value: amount,
      steps: [
        'الجزء = ' + t + ' × ' + (p * 100).toFixed(2) + '% = ' + amount.toFixed(4).replace(/\.?0+$/, ''),
        'بعد الزيادة = ' + (t + amount).toFixed(4).replace(/\.?0+$/, ''),
        'بعد الخصم = ' + (t - amount).toFixed(4).replace(/\.?0+$/, '')
      ]
    };
  }

  /* ---------- 3) تحويل وحدات ---------- */

  var UNITS = {
    length: { name: 'الطول', base: 'متر', units: { 'متر': 1, 'كيلومتر': 1000, 'سنتيمتر': 0.01, 'ملليمتر': 0.001, 'ميل': 1609.344, 'قدم': 0.3048, 'بوصة': 0.0254, 'ياردة': 0.9144 } },
    weight: { name: 'الوزن', base: 'كيلوجرام', units: { 'كيلوجرام': 1, 'جرام': 0.001, 'ملليجرام': 0.000001, 'طن': 1000, 'رطل': 0.45359237, 'أونصة': 0.028349523125 } },
    area: { name: 'المساحة', base: 'متر مربع', units: { 'متر مربع': 1, 'كيلومتر مربع': 1000000, 'سنتيمتر مربع': 0.0001, 'قدم مربع': 0.09290304, 'فدان': 4200.83, 'هكتار': 10000 } },
    volume: { name: 'الحجم', base: 'لتر', units: { 'لتر': 1, 'ملليلتر': 0.001, 'متر مكعب': 1000, 'جالون أمريكي': 3.785411784, 'كوب': 0.24 } },
    speed: { name: 'السرعة', base: 'كم/ساعة', units: { 'كم/ساعة': 1, 'متر/ثانية': 3.6, 'ميل/ساعة': 1.609344 } },
    data: { name: 'حجم البيانات', base: 'ميجابايت', units: { 'بايت': 0.000000953674316, 'كيلوبايت': 0.0009765625, 'ميجابايت': 1, 'جيجابايت': 1024, 'تيرابايت': 1048576 } },
    time: { name: 'الوقت', base: 'ثانية', units: { 'ثانية': 1, 'دقيقة': 60, 'ساعة': 3600, 'يوم': 86400, 'أسبوع': 604800 } },
    temperature: { name: 'الحرارة', base: 'مئوية', units: { 'مئوية': 1, 'فهرنهايت': 1, 'كلفن': 1 } },
    currency: { name: 'العملة (بمعدل تحدده أنت)', base: '', units: {} }
  };

  function convertUnit(value, cat, from, to, rate) {
    var v = parseNum(value);
    if (v === null) return { error: 'اكتب رقم صح.' };
    var group = UNITS[cat];
    if (!group) return { error: 'فئة مش معروفة.' };

    if (cat === 'currency') {
      var r = parseNum(rate);
      if (r === null || r <= 0) return { error: 'اكتب معدل التحويل (كام من العملة الثانية يساوي 1 من الأولى).' };
      var res = v * r;
      return { value: res, steps: ['الناتج = ' + v + ' × ' + r + ' = ' + res.toFixed(4).replace(/\.?0+$/, '')] };
    }

    if (cat === 'temperature') {
      var c;
      if (from === 'مئوية') c = v;
      else if (from === 'فهرنهايت') c = (v - 32) * 5 / 9;
      else if (from === 'كلفن') c = v - 273.15;
      else return { error: 'وحدة مش معروفة.' };
      var out;
      if (to === 'مئوية') out = c;
      else if (to === 'فهرنهايت') out = c * 9 / 5 + 32;
      else if (to === 'كلفن') out = c + 273.15;
      else return { error: 'وحدة مش معروفة.' };
      return { value: out, steps: ['المئوية = ' + c.toFixed(4).replace(/\.?0+$/, ''), 'الناتج = ' + out.toFixed(4).replace(/\.?0+$/, '') + ' ' + to] };
    }

    var f = group.units[from], t = group.units[to];
    if (f === undefined || t === undefined) return { error: 'اختار وحدتين من نفس الفئة.' };
    var base = v * f;
    var outv = base / t;
    return {
      value: outv,
      steps: [v + ' ' + from + ' = ' + (base.toFixed(6).replace(/\.?0+$/, '')) + ' ' + group.base, 'الناتج = ' + outv.toFixed(6).replace(/\.?0+$/, '') + ' ' + to]
    };
  }

  var api = {
    parseNum: parseNum, roundTo: roundTo, numberFormat: numberFormat,
    formatNumbers: formatNumbers,
    percentOf: percentOf, percentChange: percentChange, percentAdd: percentAdd,
    UNITS: UNITS, convertUnit: convertUnit
  };
  root.XTN = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
/* أدوات إكسل — بيانات تجريبية: توليد بيانات وهمية، أرقام متسلسلة، نموذج إدخال بقوائم منسدلة. */
(function (root) {
  'use strict';

  var XT = root.XT || (typeof require === 'function' ? require('./core-tools.js') : null);

  var FIRST = ['أحمد', 'محمد', 'مصطفى', 'سارة', 'منى', 'يوسف', 'خالد', 'نورهان', 'إبراهيم', 'هبة', 'عمر', 'دعاء', 'طارق', 'أمنية', 'حسن', 'ريم'];
  var LAST = ['علي', 'حسن', 'سعيد', 'محمود', 'فتحي', 'كمال', 'رمضان', 'شعبان', 'عادل', 'جمال', 'سليمان', 'منصور', 'عبد الله', 'الشريف'];
  var CITY = ['القاهرة', 'الجيزة', 'الإسكندرية', 'الفيوم', 'أسيوط', 'طنطا', 'المنصورة', 'بورسعيد', 'أسوان', 'الزقازيق', 'شبين الكوم', 'دمياط'];
  var DEPT = ['مبيعات', 'تسويق', 'مالية', 'مخازن', 'خدمة عملاء', 'تقنية'];
  var STATUS = ['جديد', 'متوقع', 'خلاص', 'ملغي'];

  function rnd(seedBox) {
    seedBox.s = (seedBox.s * 1103515245 + 12345) & 0x7fffffff;
    return seedBox.s / 0x7fffffff;
  }
  function pick(arr, seedBox) { return arr[Math.floor(rnd(seedBox) * arr.length) % arr.length]; }
  function intBetween(a, b, seedBox) { return a + Math.floor(rnd(seedBox) * (b - a + 1)); }

  function pad(n) { return n < 10 ? '0' + n : String(n); }
  function addMonths(base, n) {
    var day = base.getDate();
    var nd = new Date(base.getFullYear(), base.getMonth() + n, 1);
    var last = new Date(nd.getFullYear(), nd.getMonth() + 1, 0).getDate();
    nd.setDate(Math.min(day, last));
    return nd;
  }
  function isoDate(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }

  var TYPES = {
    name: 'اسم عربي', email: 'إيميل', phone: 'موبايل مصري', city: 'مدينة', dept: 'قسم',
    date: 'تاريخ', amount: 'مبلغ', int: 'رقم صحيح', percent: 'نسبة', status: 'حالة', code: 'كود'
  };

  function fakeData(opts) {
    opts = opts || {};
    var rowsCount = Math.max(1, Math.min(5000, +opts.rows || 20));
    var cols = opts.cols || [{ key: 'name', title: 'الاسم' }];
    var seedBox = { s: (+opts.seed || 42) & 0x7fffffff || 42 };
    var out = [cols.map(function (c) { return c.title; })];
    for (var r = 0; r < rowsCount; r++) {
      var line = [];
      for (var k = 0; k < cols.length; k++) {
        var key = cols[k].key;
        if (key === 'name') line.push(pick(FIRST, seedBox) + ' ' + pick(LAST, seedBox));
        else if (key === 'email') line.push('user' + (1000 + r) + '@example.com');
        else if (key === 'phone') line.push('01' + intBetween(0, 2, seedBox) + intBetween(10000000, 99999999, seedBox));
        else if (key === 'city') line.push(pick(CITY, seedBox));
        else if (key === 'dept') line.push(pick(DEPT, seedBox));
        else if (key === 'date') {
          var d = new Date(2025, 0, 1);
          d.setDate(d.getDate() + intBetween(0, 700, seedBox));
          line.push(isoDate(d));
        } else if (key === 'amount') line.push(Math.round(intBetween(500, 50000, seedBox)) / 1);
        else if (key === 'int') line.push(intBetween(1, 1000, seedBox));
        else if (key === 'percent') line.push(Math.round(intBetween(0, 10000, seedBox)) / 10000);
        else if (key === 'status') line.push(pick(STATUS, seedBox));
        else if (key === 'code') line.push('C-' + (1000 + r));
        else line.push('');
      }
      out.push(line);
    }
    return { rows: out, report: { rows: rowsCount, cols: cols.length } };
  }

  /* ---------- أرقام متسلسلة ---------- */

  function sequence(opts) {
    opts = opts || {};
    var count = Math.max(1, Math.min(5000, +opts.count || 10));
    var kind = opts.kind || 'numbers';
    var title = opts.title || 'م';
    var out = [[title]];
    var i, v;

    if (kind === 'dates') {
      var start = opts.start ? new Date(opts.start) : new Date(2025, 0, 1);
      if (isNaN(start.getTime())) start = new Date(2025, 0, 1);
      var step = Math.max(1, +opts.step || 1);
      var unit = opts.unit || 'day';
      for (i = 0; i < count; i++) {
        var d = new Date(start.getTime());
        if (unit === 'day') d.setDate(d.getDate() + i * step);
        else if (unit === 'week') d.setDate(d.getDate() + i * step * 7);
        else if (unit === 'month') d = addMonths(start, i * step);
        else if (unit === 'year') d = addMonths(start, i * step * 12);
        out.push([isoDate(d)]);
      }
    } else {
      var from = opts.start === '' || opts.start === undefined ? 1 : +opts.start;
      if (!isFinite(from)) from = 1;
      var inc = opts.step === '' || opts.step === undefined ? 1 : +opts.step;
      if (!isFinite(inc)) inc = 1;
      var prefix = opts.prefix || '';
      for (i = 0; i < count; i++) {
        v = from + i * inc;
        out.push([prefix ? prefix + v : v]);
      }
    }
    return { rows: out, report: { count: count, kind: kind } };
  }

  /* ---------- نموذج إدخال جاهز (xlsx بقوائم منسدلة، مبني XML بإيدينا) ---------- */

  function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function colName(i) {
    var s = '', n = i + 1;
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function sheetXml(rows, validations) {
    var x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>';
    rows.forEach(function (row, r) {
      x += '<row r="' + (r + 1) + '">';
      row.forEach(function (v, c) {
        if (v === null || v === undefined || v === '') return;
        var ref = colName(c) + (r + 1);
        var style = r === 0 ? ' s="1"' : '';
        if (typeof v === 'number') x += '<c r="' + ref + '"' + style + '><v>' + v + '</v></c>';
        else x += '<c r="' + ref + '"' + style + ' t="inlineStr"><is><t xml:space="preserve">' + esc(v) + '</t></is></c>';
      });
      x += '</row>';
    });
    x += '</sheetData>';
    if (validations && validations.length) {
      x += '<dataValidations count="' + validations.length + '">';
      validations.forEach(function (v) {
        x += '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="' + v.range + '"><formula1>' + esc(v.formula) + '</formula1></dataValidation>';
      });
      x += '</dataValidations>';
    }
    return x + '</worksheet>';
  }

  function buildTemplateXlsx(opts) {
    opts = opts || {};
    var dataSheet = XT.safeSheetName(opts.dataSheet || 'البيانات', {});
    var listSheet = XT.safeSheetName(opts.listSheet || 'القوائم', { 'البيانات': true });
    var fields = (opts.fields || []).filter(function (f) { return f && f.title; });
    if (!fields.length) fields = [{ title: 'الاسم' }, { title: 'القسم', list: ['أ', 'ب'] }];

    var header = fields.map(function (f) { return f.title; });
    var dataRows = [header];
    for (var i = 0; i < 50; i++) dataRows.push(fields.map(function () { return ''; }));

    var lists = [];
    var listRows = [];
    var maxLen = 0;
    fields.forEach(function (f) {
      if (f.list && f.list.length) {
        var col = lists.length;
        lists.push({ col: col, items: f.list, title: f.title });
        if (f.list.length > maxLen) maxLen = f.list.length;
      }
    });
    listRows.push(lists.map(function (l) { return l.title; }));
    for (var r = 0; r < maxLen; r++) {
      listRows.push(lists.map(function (l) { return l.items[r] === undefined ? '' : l.items[r]; }));
    }

    var validations = [];
    fields.forEach(function (f, idx) {
      if (!f.list || !f.list.length) return;
      var li = -1;
      lists.forEach(function (l, k) { if (l.title === f.title) li = k; });
      if (li < 0) return;
      var range = colName(idx) + '2:' + colName(idx) + '51';
      validations.push({
        range: range,
        formula: listSheet + '!$' + colName(li) + '$2:$' + colName(li) + '$' + (f.list.length + 1)
      });
    });

    var files = [];
    function add(name, text) { files.push({ name: name, data: new TextEncoder().encode(text) }); }

    add('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '</Types>');

    add('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>');

    add('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="' + esc(dataSheet) + '" sheetId="1" r:id="rId1"/><sheet name="' + esc(listSheet) + '" sheetId="2" r:id="rId2"/></sheets>' +
      '</workbook>');

    add('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>');

    add('xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
      '</styleSheet>');

    add('xl/worksheets/sheet1.xml', sheetXml(dataRows, validations));
    add('xl/worksheets/sheet2.xml', sheetXml(listRows, []));

    return { bytes: XT.zipStore(files), report: { fields: fields.length, lists: lists.length, validations: validations.length } };
  }

  var api = {
    TYPES: TYPES, fakeData: fakeData, sequence: sequence, buildTemplateXlsx: buildTemplateXlsx,
    FIRST: FIRST, CITY: CITY, DEPT: DEPT, STATUS: STATUS
  };
  root.XTG = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
/* رسوم بيانية SVG بدون أي مكتبة خارجية — كلها نص جوه الصفحة. */
(function (root) {
  'use strict';

  function fmt(n, digits) {
    if (n === null || n === undefined || !isFinite(n)) return '';
    var d = digits === undefined ? 2 : digits;
    return Math.abs(n) >= 1000 ? Number(n.toFixed(0)).toLocaleString('en-US') : String(Number(n.toFixed(d)));
  }

  function short(n) {
    if (n === null || n === undefined || !isFinite(n)) return '';
    var a = Math.abs(n);
    if (a >= 1e9) return fmt(n / 1e9, 1) + 'B';
    if (a >= 1e6) return fmt(n / 1e6, 1) + 'M';
    if (a >= 1e3) return fmt(n / 1e3, 1) + 'K';
    return fmt(n, 2);
  }

  function niceMax(max) {
    if (!(max > 0)) return 1;
    var exp = Math.floor(Math.log10(max));
    var base = Math.pow(10, exp);
    var f = max / base;
    var step = f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10;
    return step * base;
  }

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function truncate(s, n) {
    s = String(s == null ? '' : s);
    return s.length > n ? s.slice(0, n - 1) + '…' : s;
  }

  var PALETTE = ['#0e7c66', '#1f6feb', '#b45309', '#7c3aed', '#be123c', '#0f766e', '#4d7c0f', '#a16207', '#0369a1', '#9333ea'];

  function svgWrap(w, h, inner, title) {
    return '<svg viewBox="0 0 ' + w + ' ' + h + '" width="100%" height="auto" role="img" aria-label="' + esc(title || 'رسم بياني') +
      '" xmlns="http://www.w3.org/2000/svg" font-family="Segoe UI,Tahoma,sans-serif">' +
      '<rect width="' + w + '" height="' + h + '" fill="#ffffff"/>' + inner + '</svg>';
  }

  function axes(w, h, m, maxV, ticks) {
    var out = '';
    var plotH = h - m.top - m.bottom;
    for (var i = 0; i <= ticks; i++) {
      var y = m.top + plotH - (plotH * i / ticks);
      out += '<line x1="' + m.left + '" y1="' + y + '" x2="' + (w - m.right) + '" y2="' + y + '" stroke="#e6ecea" stroke-width="1"/>';
      out += '<text x="' + (m.left - 8) + '" y="' + (y + 4) + '" font-size="11" fill="#5c6b66" text-anchor="end">' + short(maxV * i / ticks) + '</text>';
    }
    return out;
  }

  function barChart(labels, values, opts) {
    opts = opts || {};
    var w = 760, h = opts.height || 380;
    var m = { top: 22, right: 18, bottom: 78, left: 64 };
    var n = Math.max(labels.length, 1);
    var plotW = w - m.left - m.right, plotH = h - m.top - m.bottom;
    var maxV = niceMax(Math.max.apply(null, values.map(function (v) { return v || 0; }).concat([0])));
    var bw = Math.max(6, Math.min(64, plotW / n * 0.62));
    var gap = plotW / n;
    var out = axes(w, h, m, maxV, 5);
    labels.forEach(function (lab, i) {
      var v = values[i] || 0;
      var bh = maxV ? (Math.max(0, v) / maxV) * plotH : 0;
      var x = m.left + gap * i + (gap - bw) / 2;
      var y = m.top + plotH - bh;
      out += '<rect x="' + x.toFixed(1) + '" y="' + y.toFixed(1) + '" width="' + bw.toFixed(1) + '" height="' + bh.toFixed(1) +
        '" rx="3" fill="' + (opts.color || PALETTE[0]) + '"><title>' + esc(lab) + ': ' + esc(fmt(v)) + '</title></rect>';
      if (n <= 16) out += '<text x="' + (x + bw / 2).toFixed(1) + '" y="' + (y - 5).toFixed(1) + '" font-size="10.5" fill="#12211d" text-anchor="middle">' + esc(short(v)) + '</text>';
      var lx = m.left + gap * i + gap / 2;
      out += '<text x="' + lx.toFixed(1) + '" y="' + (h - m.bottom + 14) + '" font-size="11" fill="#5c6b66" text-anchor="end" transform="rotate(-38 ' + lx.toFixed(1) + ' ' + (h - m.bottom + 14) + ')">' + esc(truncate(lab, 14)) + '</text>';
    });
    out += '<line x1="' + m.left + '" y1="' + (m.top + plotH) + '" x2="' + (w - m.right) + '" y2="' + (m.top + plotH) + '" stroke="#b9d3cb" stroke-width="1.2"/>';
    return svgWrap(w, h, out, opts.title || 'رسم أعمدة');
  }

  function lineChart(labels, values, opts) {
    opts = opts || {};
    var w = 760, h = opts.height || 380;
    var m = { top: 22, right: 18, bottom: 78, left: 64 };
    var n = Math.max(labels.length, 1);
    var plotW = w - m.left - m.right, plotH = h - m.top - m.bottom;
    var maxV = niceMax(Math.max.apply(null, values.map(function (v) { return v || 0; }).concat([0])));
    var out = axes(w, h, m, maxV, 5);
    var step = n > 1 ? plotW / (n - 1) : 0;
    var pts = values.map(function (v, i) {
      var x = m.left + (n > 1 ? step * i : plotW / 2);
      var y = m.top + plotH - (maxV ? (Math.max(0, v || 0) / maxV) * plotH : 0);
      return [x, y];
    });
    if (pts.length > 1) {
      out += '<polyline fill="none" stroke="' + (opts.color || PALETTE[1]) + '" stroke-width="2.4" points="' +
        pts.map(function (p) { return p[0].toFixed(1) + ',' + p[1].toFixed(1); }).join(' ') + '"/>';
    }
    pts.forEach(function (p, i) {
      out += '<circle cx="' + p[0].toFixed(1) + '" cy="' + p[1].toFixed(1) + '" r="3.2" fill="#fff" stroke="' + (opts.color || PALETTE[1]) + '" stroke-width="2"><title>' +
        esc(labels[i]) + ': ' + esc(fmt(values[i])) + '</title></circle>';
      if (n <= 18 || i % Math.ceil(n / 14) === 0) {
        out += '<text x="' + p[0].toFixed(1) + '" y="' + (h - m.bottom + 14) + '" font-size="11" fill="#5c6b66" text-anchor="end" transform="rotate(-38 ' + p[0].toFixed(1) + ' ' + (h - m.bottom + 14) + ')">' + esc(truncate(labels[i], 14)) + '</text>';
      }
    });
    out += '<line x1="' + m.left + '" y1="' + (m.top + plotH) + '" x2="' + (w - m.right) + '" y2="' + (m.top + plotH) + '" stroke="#b9d3cb" stroke-width="1.2"/>';
    return svgWrap(w, h, out, opts.title || 'رسم خط');
  }

  function pieChart(labels, values, opts) {
    opts = opts || {};
    var w = 760, h = opts.height || 380;
    var total = values.reduce(function (a, b) { return a + (b > 0 ? b : 0); }, 0);
    if (!total) return svgWrap(w, h, '<text x="' + w / 2 + '" y="' + h / 2 + '" text-anchor="middle" font-size="14" fill="#5c6b66">مفيش قيم موجبة للرسم</text>');
    var cx = 210, cy = h / 2, r = Math.min(h / 2 - 26, 150);
    var angle = -Math.PI / 2, out = '';
    labels.forEach(function (lab, i) {
      var v = values[i] > 0 ? values[i] : 0;
      if (!v) return;
      var sweep = (v / total) * Math.PI * 2;
      var x1 = cx + r * Math.cos(angle), y1 = cy + r * Math.sin(angle);
      var x2 = cx + r * Math.cos(angle + sweep), y2 = cy + r * Math.sin(angle + sweep);
      var large = sweep > Math.PI ? 1 : 0;
      out += '<path d="M' + cx + ',' + cy + ' L' + x1.toFixed(1) + ',' + y1.toFixed(1) + ' A' + r + ',' + r + ' 0 ' + large + ' 1 ' + x2.toFixed(1) + ',' + y2.toFixed(1) + ' Z" fill="' +
        PALETTE[i % PALETTE.length] + '"><title>' + esc(lab) + ': ' + esc(fmt(v)) + ' (' + (v / total * 100).toFixed(1) + '%)</title></path>';
      if (sweep > 0.28) {
        var mid = angle + sweep / 2;
        out += '<text x="' + (cx + r * 0.62 * Math.cos(mid)).toFixed(1) + '" y="' + (cy + r * 0.62 * Math.sin(mid) + 4).toFixed(1) +
          '" font-size="11" fill="#fff" text-anchor="middle">' + (v / total * 100).toFixed(0) + '%</text>';
      }
      angle += sweep;
    });
    var ly = 40;
    labels.slice(0, 12).forEach(function (lab, i) {
      var v = values[i] > 0 ? values[i] : 0;
      if (!v) return;
      out += '<rect x="430" y="' + (ly - 9) + '" width="11" height="11" rx="2" fill="' + PALETTE[i % PALETTE.length] + '"/>';
      out += '<text x="420" y="' + ly + '" font-size="11.5" fill="#12211d" text-anchor="end">' + esc(truncate(lab, 22)) + '</text>';
      out += '<text x="450" y="' + ly + '" font-size="11" fill="#5c6b66">' + esc(fmt(v)) + ' · ' + (v / total * 100).toFixed(1) + '%</text>';
      ly += 24;
    });
    return svgWrap(w, h, out, opts.title || 'رسم دائري');
  }

  var api = { bar: barChart, line: lineChart, pie: pieChart, fmt: fmt, short: short, PALETTE: PALETTE };
  root.XC = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
/* أدوات إكسل — واجهة الاستخدام */
(function () {
  'use strict';

  var XLSX = window.XLSX, XT = window.XT, Cleaner = window.Cleaner;
  var $ = function (id) { return document.getElementById(id); };

  function toArray(list) {
    var out = [];
    for (var i = 0; i < list.length; i++) out.push(list[i]);
    return out;
  }

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function humanSize(b) {
    if (b < 1024) return b + ' بايت';
    if (b < 1024 * 1024) return (b / 1024).toFixed(0) + ' كيلوبايت';
    return (b / (1024 * 1024)).toFixed(1) + ' ميجابايت';
  }

  function showErr(id, msg) {
    var box = $(id);
    if (!box) return;
    if (!msg) { box.style.display = 'none'; box.textContent = ''; return; }
    box.textContent = msg;
    box.style.display = 'block';
  }

  function busy(id, on) { var b = $(id); if (b) b.style.display = on ? 'block' : 'none'; }

  function segMark(name) {
    Array.prototype.forEach.call(document.querySelectorAll('input[name="' + name + '"]'), function (r) {
      r.parentElement.classList.toggle('sel', r.checked);
    });
  }

  function segInit() {
    ['mg-mode', 'cv-to', 'sp-out'].forEach(function (n) {
      Array.prototype.forEach.call(document.querySelectorAll('input[name="' + n + '"]'), function (r) {
        r.addEventListener('change', function () { segMark(n); });
      });
      segMark(n);
    });
  }

  function download(name, data, type) {
    var blob = data instanceof Blob ? data : new Blob([data], { type: type || 'application/octet-stream' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }

  function stats(containerId, items) {
    var box = $(containerId);
    box.innerHTML = items.map(function (it) {
      return '<div class="stat' + (it.good ? ' good' : '') + '"><b>' + esc(it.value) + '</b><span>' + esc(it.label) + '</span></div>';
    }).join('');
  }

  function previewTable(rows, maxRows, maxCols) {
    maxRows = maxRows || 8; maxCols = maxCols || 8;
    if (!rows || !rows.length) return '<p class="sub" style="margin:10px">مفيش بيانات.</p>';
    var width = Math.min(XT.maxWidth(rows), maxCols);
    var html = '<table><thead><tr><th style="color:#98a4a0">#</th>';
    for (var c = 0; c < width; c++) html += '<th>' + esc(XT.toText(rows[0][c]) || ('عمود ' + (c + 1))) + '</th>';
    html += '</tr></thead><tbody>';
    for (var r = 1; r < Math.min(rows.length, maxRows + 1); r++) {
      html += '<tr><td style="color:#98a4a0">' + r + '</td>';
      for (var c2 = 0; c2 < width; c2++) html += '<td>' + esc(XT.toText(rows[r][c2])) + '</td>';
      html += '</tr>';
    }
    html += '</tbody></table>';
    return html;
  }

  function tableFromAoA(rows, cls) {
    if (!rows || !rows.length) return '';
    var html = '<div class="tblwrap"><table class="' + (cls || '') + '"><tbody>';
    rows.forEach(function (r, i) {
      html += '<tr>' + r.map(function (v) { return (i === 0 ? '<th>' : '<td>') + esc(XT.toText(v)) + (i === 0 ? '</th>' : '</td>'); }).join('') + '</tr>';
    });
    return html + '</tbody></table></div>';
  }

  /* ---------- قراءة الملفات ---------- */

  function parseFile(file) {
    return file.arrayBuffer().then(function (buf) {
      var wb = XT.readWorkbook(buf, file.name);
      if (!wb || !wb.SheetNames.length) throw new Error('empty');
      var sheets = wb.SheetNames.map(function (nm) {
        return { name: nm, rows: XT.gridFromSheet(wb.Sheets[nm]) };
      });
      return { file: file, name: file.name, size: file.size, wb: wb, sheets: sheets };
    });
  }

  function readFiles(fileList, onEach, onDone) {
    var files = Array.prototype.slice.call(fileList || []);
    if (!files.length) return;
    var ok = [], failed = [];
    var i = 0;
    function next() {
      if (i >= files.length) { if (onDone) onDone(ok, failed); return; }
      var f = files[i++];
      parseFile(f).then(function (parsed) { ok.push(parsed); next(); })
        .catch(function () { failed.push(f.name); next(); });
    }
    next();
  }

  /* ---------- المسارات ---------- */

  var ROUTES = ['clean', 'merge', 'split', 'convert', 'compare', 'pivot', 'group', 'stats', 'chart',
    'splitcol', 'joincols', 'types', 'dates', 'mergesheets', 'extract', 'print', 'comparesheets',
    'filter', 'lookup', 'freq', 'dash', 'cond', 'summary',
    'textclean', 'hamza', 'mojibake', 'names', 'tashkeel',
    'transpose', 'unpivot', 'fillcells', 'splitrows',
    'fgen', 'fvalues', 'fexplain',
    'numbers', 'percent', 'units',
    'fakedata', 'sequence', 'template'];
  var VIEW_MAP = { splitcol: 'columns', joincols: 'columns', types: 'columns', dates: 'columns', mergesheets: 'sheets', extract: 'sheets',
    filter: 'extra', lookup: 'extra', freq: 'extra', dash: 'extra', cond: 'extra', summary: 'extra',
    textclean: 'text', hamza: 'text', mojibake: 'text', names: 'text', tashkeel: 'text',
    transpose: 'rows', unpivot: 'rows', fillcells: 'rows', splitrows: 'rows',
    fgen: 'formulas', fvalues: 'formulas', fexplain: 'formulas',
    numbers: 'numbers', percent: 'numbers', units: 'numbers',
    fakedata: 'gen', sequence: 'gen', template: 'gen' };

  function route() {
    var raw = (location.hash || '').replace(/^#\/?/, '');
    var bits = raw.split('?');
    var h = bits[0].replace(/\/$/, '');
    var preset = bits[1] || '';
    if (ROUTES.indexOf(h) < 0) h = '';
    if (h === 'clean') applyCleanPreset(preset);
    var viewName = VIEW_MAP[h] || h || 'home';
    Array.prototype.forEach.call(document.querySelectorAll('.view'), function (v) {
      v.hidden = (v.id !== 'view-' + viewName);
    });
    if (VIEW_MAP[h] && typeof window.XTR_MODE === 'function') window.XTR_MODE(h);
    if (VIEW_MAP[h] === 'sheets' && typeof window.XTSH_MODE === 'function') window.XTSH_MODE(h);
    if (VIEW_MAP[h] === 'extra' && typeof window.XTEX_MODE === 'function') window.XTEX_MODE(h);
    if (VIEW_MAP[h] === 'text' && typeof window.XTTX_MODE === 'function') window.XTTX_MODE(h);
    if (VIEW_MAP[h] === 'rows' && typeof window.XTRW_MODE === 'function') window.XTRW_MODE(h);
    if (VIEW_MAP[h] === 'formulas' && typeof window.XTFM_MODE === 'function') window.XTFM_MODE(h);
    if (VIEW_MAP[h] === 'numbers' && typeof window.XTNV_MODE === 'function') window.XTNV_MODE(h);
    if (VIEW_MAP[h] === 'gen' && typeof window.XTGN_MODE === 'function') window.XTGN_MODE(h);
    Array.prototype.forEach.call(document.querySelectorAll('#nav a'), function (a) {
      var r = a.getAttribute('data-route');
      if (r === h) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current');
    });
    window.scrollTo(0, 0);
  }

  function applyCleanPreset(preset) {
    var all = ['cl-o-unifyHeaders', 'cl-o-trimSpaces', 'cl-o-normalizeDates', 'cl-o-numbersAsText', 'cl-o-removeEmptyRows', 'cl-o-removeDuplicates'];
    if (preset === 'dupes') {
      all.forEach(function (id) { var n = $(id); if (n) n.checked = (id === 'cl-o-removeDuplicates'); });
      var hdr = $('cl-o-headerRow'); if (hdr) hdr.checked = true;
      if (cleanState.sheets.length) cleanRun();
    } else if (preset === 'dates') {
      all.forEach(function (id) { var n = $(id); if (n) n.checked = (id === 'cl-o-normalizeDates'); });
      var hdr2 = $('cl-o-headerRow'); if (hdr2) hdr2.checked = true;
      if (cleanState.sheets.length) cleanRun();
    } else if (preset === 'types') {
      all.forEach(function (id) { var n = $(id); if (n) n.checked = (id === 'cl-o-numbersAsText' || id === 'cl-o-normalizeDates'); });
      var hdr3 = $('cl-o-headerRow'); if (hdr3) hdr3.checked = true;
      if (cleanState.sheets.length) cleanRun();
    }
  }

  function bindDrop(zoneId, inputId, onFiles) {
    var zone = $(zoneId), input = $(inputId);
    if (!zone || !input) return;
    zone.addEventListener('click', function () { input.click(); });
    zone.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); }
    });
    ['dragenter', 'dragover'].forEach(function (ev) {
      zone.addEventListener(ev, function (e) { e.preventDefault(); zone.classList.add('over'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      zone.addEventListener(ev, function (e) { e.preventDefault(); zone.classList.remove('over'); });
    });
    zone.addEventListener('drop', function (e) {
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) onFiles(toArray(e.dataTransfer.files));
    });
    input.addEventListener('change', function () {
      if (input.files && input.files.length) onFiles(toArray(input.files));
      input.value = '';
    });
  }

  /* ================= 1. تنضيف ================= */

  var cleanState = { name: '', sheets: [], results: null };

  function cleanOptions() {
    return {
      headerRow: $('cl-o-headerRow').checked,
      unifyHeaders: $('cl-o-unifyHeaders').checked,
      trimSpaces: $('cl-o-trimSpaces').checked,
      normalizeDates: $('cl-o-normalizeDates').checked,
      dateFormat: $('cl-o-dateFormat').value,
      numbersAsText: $('cl-o-numbersAsText').checked,
      removeEmptyRows: $('cl-o-removeEmptyRows').checked,
      removeDuplicates: $('cl-o-removeDuplicates').checked
    };
  }

  function cleanRun() {
    if (!cleanState.sheets.length) return;
    var opts = cleanOptions();
    cleanState.results = cleanState.sheets.map(function (s) {
      return Cleaner.cleanSheet(s.name, s.rows, opts);
    });
    cleanRender(opts);
  }

  function cleanRender(opts) {
    var res = cleanState.results;
    var totalIn = 0, totalOut = 0, used = res.filter(function (r) { return !r.empty; });
    res.forEach(function (r) { totalIn += r.rowsIn; totalOut += r.rowsOut; });

    $('cl-resSub').textContent = cleanState.name + ' — ' + used.length + ' شيت فيها بيانات من ' + res.length + '.';
    stats('cl-stats', [
      { value: totalIn, label: 'صف قبل التنضيف' },
      { value: totalOut, label: 'صف بعد التنضيف', good: true },
      { value: Math.max(0, totalIn - totalOut), label: 'صف اتشال' },
      { value: used.reduce(function (a, r) { return a + r.cols; }, 0), label: 'عمود' }
    ]);

    var html = '';
    res.forEach(function (r) {
      if (r.empty) { html += '<div class="sheetblock"><h3>' + esc(r.name) + '</h3><p class="sub" style="margin:0">شيت فاضي، اتساب زي ما هو.</p></div>'; return; }
      html += '<div class="sheetblock"><h3>' + esc(r.name) + ' <span class="hint" style="font-weight:400;color:#5c6b66">— ' + r.rowsIn + ' صف دخل، ' + r.rowsOut + ' صف خرج</span></h3><ul class="steps">';
      r.steps.forEach(function (s) {
        var on = s.count > 0;
        html += '<li><span class="mark ' + (on ? 'on' : 'off') + '">' + (on ? '✓' : '–') + '</span><div><div class="t">' + esc(s.label) + '</div><div class="d">' +
          (on ? esc(s.count + ' ' + s.unit) : 'مفيش حاجة محتاجة تعديل') +
          (s.note ? ' — ' + esc(s.note) : '') + '</div>';
        if (s.items && s.items.length) {
          html += '<div class="d" style="margin-top:4px">' + s.items.slice(0, 4).map(function (it) {
            if (it.before !== undefined) return '<code>' + esc(it.before) + '</code> → <code>' + esc(it.after) + '</code>';
            return '<code>' + esc(it.col + ': ' + it.before) + '</code> → <code>' + esc(it.after) + '</code>';
          }).join(' · ') + (s.more ? ' و' + s.more + ' غيرها' : '') + '</div>';
        }
        html += '</div></li>';
      });
      html += '</ul></div>';
    });
    $('cl-steps').innerHTML = html;

    var first = used[0];
    if (first) {
      var rows = opts.headerRow ? [first.headers].concat(first.rows) : first.rows;
      $('cl-previewSub').textContent = 'من شيت «' + first.name + '» — أول ' + Math.min(8, first.rows.length) + ' صف.';
      $('cl-preview').innerHTML = previewTable(rows, 8, 8);
    } else {
      $('cl-preview').innerHTML = '<p class="sub" style="margin:10px">كل الشيتات فاضية.</p>';
    }
    $('cl-results').hidden = false;
  }

  function cleanWorkbookOut() {
    var opts = cleanOptions();
    var sheets = cleanState.results.filter(function (r) { return !r.empty; }).map(function (r) {
      return { name: r.name, rows: opts.headerRow ? [r.headers].concat(r.rows) : r.rows };
    });
    if (!sheets.length) sheets = [{ name: 'ناتج', rows: [['مفيش بيانات']] }];
    return XT.wbFromSheets(sheets);
  }

  function initClean() {
    bindDrop('cl-drop', 'cl-file', function (files) {
      showErr('cl-error', '');
      readFiles(files.slice(0, 1), null, function (ok, failed) {
        if (!ok.length) { showErr('cl-error', 'مش قادرين نقرا الملف ده. جرّب تحفظه من جديد بصيغة xlsx أو CSV.'); return; }
        var p = ok[0];
        cleanState = { name: p.name, sheets: p.sheets, results: null };
        var rows = p.sheets.reduce(function (a, s) { return a + s.rows.length; }, 0);
        $('cl-fname').textContent = p.name;
        $('cl-fmeta').textContent = humanSize(p.size) + ' · ' + p.sheets.length + ' شيت · ' + rows + ' صف';
        $('cl-drop').hidden = true;
        $('cl-filebox').style.display = 'flex';
        $('cl-options').hidden = false;
        cleanRun();
      });
    });
    ['cl-o-headerRow', 'cl-o-unifyHeaders', 'cl-o-trimSpaces', 'cl-o-normalizeDates', 'cl-o-dateFormat',
      'cl-o-numbersAsText', 'cl-o-removeEmptyRows', 'cl-o-removeDuplicates'].forEach(function (id) {
      var n = $(id);
      n.addEventListener('change', cleanRun);
    });
    $('cl-reset').addEventListener('click', function () {
      cleanState = { name: '', sheets: [], results: null };
      $('cl-drop').hidden = false;
      $('cl-filebox').style.display = 'none';
      $('cl-options').hidden = true;
      $('cl-results').hidden = true;
    });
    $('cl-dl-xlsx').addEventListener('click', function () {
      if (!cleanState.results) return;
      var buf = XT.writeWorkbook(cleanWorkbookOut());
      download(XT.safeFileName(cleanState.name.replace(/\.[^.]+$/, '')) + ' - نضيف.xlsx', new Uint8Array(buf), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });
    $('cl-dl-csv').addEventListener('click', function () {
      if (!cleanState.results) return;
      var opts = cleanOptions();
      var used = cleanState.results.filter(function (r) { return !r.empty; });
      var enc = new TextEncoder();
      var files = used.map(function (r) {
        var rows = opts.headerRow ? [r.headers].concat(r.rows) : r.rows;
        return { name: XT.safeFileName(r.name) + '.csv', data: enc.encode('\uFEFF' + XT.sheetToCsv(rows)) };
      });
      var base = XT.safeFileName(cleanState.name.replace(/\.[^.]+$/, ''));
      if (files.length === 1) download(files[0].name, new Blob([files[0].data], { type: 'text/csv;charset=utf-8' }));
      else download(base + ' - CSV.zip', new Blob([XT.zipStore(files)], { type: 'application/zip' }));
    });
  }

  /* ================= 2. دمج ================= */

  var mergeState = { files: [], out: null };

  function mergeMode() {
    var r = document.querySelector('input[name="mg-mode"]:checked');
    return r ? r.value : 'sheets';
  }

  function mergeRenderList() {
    var list = $('mg-list');
    if (!mergeState.files.length) { list.innerHTML = ''; $('mg-options').hidden = true; return; }
    list.innerHTML = mergeState.files.map(function (item, i) {
      var sheets = item.sheets.map(function (s, j) {
        return '<label><input type="checkbox" data-file="' + i + '" data-sheet="' + j + '"' + (s.checked ? ' checked' : '') + '>' +
          esc(s.name) + ' <span style="color:#5c6b66">(' + Math.max(0, s.rows.length - 1) + ' صف)</span></label>';
      }).join('');
      return '<li><div class="frow"><div><div class="fname">' + esc(item.name) + '</div>' +
        '<div class="fmeta">' + humanSize(item.size) + ' · ' + item.sheets.length + ' شيت</div></div>' +
        '<button class="rm" type="button" data-remove="' + i + '">شيل الملف</button></div>' +
        '<div class="sheets">' + sheets + '</div></li>';
    }).join('');
    $('mg-options').hidden = false;
    updateMergeWhy();
  }

  function updateMergeWhy() {
    $('mg-modeWhy').textContent = mergeMode() === 'sheets'
      ? 'كل شيت مختار هيبقى شيت لوحده في الملف الناتج.'
      : 'كل الصفوف هتتجمع في شيت واحد، والأعمدة بتتطابق بالاسم — عمود جديد يتضاف في الآخر.';
  }

  function initMerge() {
    bindDrop('mg-drop', 'mg-file', function (files) {
      showErr('mg-error', '');
      readFiles(files, null, function (ok, failed) {
        ok.forEach(function (p) {
          mergeState.files.push({
            name: p.name, size: p.size, wb: p.wb,
            sheets: p.sheets.map(function (s) { return { name: s.name, rows: s.rows, checked: true }; })
          });
        });
        if (failed.length) showErr('mg-error', 'مش قادرين نقرا: ' + failed.join('، '));
        mergeRenderList();
      });
    });
    $('mg-list').addEventListener('change', function (e) {
      var t = e.target;
      if (t.type === 'checkbox') mergeState.files[+t.getAttribute('data-file')].sheets[+t.getAttribute('data-sheet')].checked = t.checked;
    });
    $('mg-list').addEventListener('click', function (e) {
      var b = e.target.closest('[data-remove]');
      if (!b) return;
      mergeState.files.splice(+b.getAttribute('data-remove'), 1);
      mergeState.out = null;
      $('mg-results').hidden = true;
      mergeRenderList();
    });
    Array.prototype.forEach.call(document.querySelectorAll('input[name="mg-mode"]'), function (r) {
      r.addEventListener('change', function () { segMark(r.name); updateMergeWhy(); });
    });
    $('mg-run').addEventListener('click', function () {
      showErr('mg-error2', '');
      var inputs = mergeState.files.map(function (f) {
        return { fileName: f.name, sheets: f.sheets.filter(function (s) { return s.checked; }) };
      }).filter(function (f) { return f.sheets.length; });
      if (inputs.length < 1 || inputs.reduce(function (a, f) { return a + f.sheets.length; }, 0) < 1) {
        showErr('mg-error2', 'اختار شيت واحد على الأقل من ملف واحد على الأقل.');
        return;
      }
      busy('mg-busy', true);
      setTimeout(function () {
        try {
          var out = XT.mergeSheets(inputs, {
            mode: mergeMode(),
            headerRow: $('mg-headerRow').checked,
            addSource: $('mg-addSource').checked
          });
          mergeState.out = out;
          mergeRenderResult(out);
        } catch (err) {
          showErr('mg-error2', 'حصلت مشكلة في الدمج: ' + err.message);
        }
        busy('mg-busy', false);
      }, 20);
    });
    $('mg-dl').addEventListener('click', function () {
      if (!mergeState.out) return;
      var buf = XT.writeWorkbook(mergeState.out.wb);
      download('ملف مدموج.xlsx', new Uint8Array(buf), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });
  }

  function mergeRenderResult(out) {
    var r = out.report;
    $('mg-resSub').textContent = r.mode === 'sheets'
      ? 'الناتج فيه ' + out.wb.SheetNames.length + ' شيت.'
      : 'كل الصفوف في شيت واحد باسم «مدموج».';
    stats('mg-stats', [
      { value: r.sheets.length, label: 'شيت دخل' },
      { value: out.wb.SheetNames.length, label: 'شيت في الناتج' },
      { value: r.totalRows, label: 'صف بيانات', good: true },
      { value: mergeState.files.length, label: 'ملف' }
    ]);
    var rows = [['الشيت', 'الملف', 'صفوف دخلت']].concat(r.sheets.map(function (s) { return [s.sheet, s.file, s.rowsIn]; }));
    $('mg-sheetsTable').innerHTML = tableFromAoA(rows);
    var wbFirst = XT.gridFromSheet(out.wb.Sheets[out.wb.SheetNames[0]]);
    $('mg-preview').innerHTML = previewTable(wbFirst, 8, 8);
    $('mg-results').hidden = false;
  }

  /* ================= 3. تقسيم ================= */

  var splitState = { name: '', sheets: [], out: null };

  function splitSheet() {
    var idx = +$('sp-sheet').value || 0;
    return splitState.sheets[idx];
  }

  function splitFillColumns() {
    var s = splitSheet();
    var sel = $('sp-col');
    sel.innerHTML = '';
    if (!s) return;
    var header = s.rows[0] || [];
    var width = XT.maxWidth(s.rows);
    for (var i = 0; i < width; i++) {
      var name = XT.toText(header[i]).trim() || ('عمود ' + (i + 1));
      var opt = document.createElement('option');
      opt.value = i;
      opt.textContent = name;
      sel.appendChild(opt);
    }
  }

  function initSplit() {
    bindDrop('sp-drop', 'sp-file', function (files) {
      showErr('sp-error', '');
      readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { showErr('sp-error', 'مش قادرين نقرا الملف ده.'); return; }
        var p = ok[0];
        splitState = { name: p.name, sheets: p.sheets, out: null };
        var rows = p.sheets.reduce(function (a, s) { return a + s.rows.length; }, 0);
        $('sp-fname').textContent = p.name;
        $('sp-fmeta').textContent = humanSize(p.size) + ' · ' + p.sheets.length + ' شيت · ' + rows + ' صف';
        $('sp-drop').hidden = true;
        $('sp-filebox').style.display = 'flex';
        var sel = $('sp-sheet');
        sel.innerHTML = p.sheets.map(function (s, i) { return '<option value="' + i + '">' + esc(s.name) + ' (' + s.rows.length + ' صف)</option>'; }).join('');
        $('sp-options').hidden = false;
        splitFillColumns();
      });
    });
    $('sp-sheet').addEventListener('change', splitFillColumns);
    $('sp-reset').addEventListener('click', function () {
      splitState = { name: '', sheets: [], out: null };
      $('sp-drop').hidden = false;
      $('sp-filebox').style.display = 'none';
      $('sp-options').hidden = true;
      $('sp-results').hidden = true;
    });
    $('sp-run').addEventListener('click', function () {
      showErr('sp-error2', '');
      var s = splitSheet();
      if (!s) return;
      var col = +$('sp-col').value || 0;
      busy('sp-busy', true);
      setTimeout(function () {
        try {
          var res = XT.splitRows(s.rows, col, { headerRow: $('sp-headerRow').checked });
          if (!res.groups.length) { showErr('sp-error2', 'مفيش صفوف في الشيت ده.'); busy('sp-busy', false); return; }
          if (res.groups.length > 300) { showErr('sp-error2', 'العمود ده فيه ' + res.groups.length + ' قيمة مختلفة — أكتر من 300. اختار عمود تاني.'); busy('sp-busy', false); return; }
          var base = XT.safeFileName(splitState.name.replace(/\.[^.]+$/, ''));
          var kind = document.querySelector('input[name="sp-out"]:checked').value;
          if (kind === 'zip') {
            var files = XT.groupsToFiles(res.groups, res.header, base);
            splitState.out = { blob: new Blob([XT.zipStore(files)], { type: 'application/zip' }), name: base + ' - مقسم.zip', count: files.length };
          } else {
            var wb = XT.groupsToWorkbook(res.groups, res.header);
            splitState.out = { blob: new Blob([new Uint8Array(XT.writeWorkbook(wb))], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name: base + ' - مقسم.xlsx', count: wb.SheetNames.length };
          }
          $('sp-resSub').textContent = 'اتقسم حسب عمود «' + ($('sp-col').selectedOptions[0] || {}).textContent + '».';
          stats('sp-stats', [
            { value: res.groups.length, label: 'مجموعة', good: true },
            { value: res.total, label: 'صف' },
            { value: kind === 'zip' ? 'ZIP' : 'Excel', label: 'شكل الناتج' }
          ]);
          var rows = [['القيمة', 'عدد الصفوف']].concat(res.groups.map(function (g) { return [g.key, g.rows.length]; }));
          $('sp-groups').innerHTML = tableFromAoA(rows);
          $('sp-results').hidden = false;
        } catch (err) {
          showErr('sp-error2', 'حصلت مشكلة: ' + err.message);
        }
        busy('sp-busy', false);
      }, 20);
    });
    $('sp-dl').addEventListener('click', function () {
      if (!splitState.out) return;
      download(splitState.out.name, splitState.out.blob);
    });
  }

  /* ================= 4. تحويل ================= */

  var convertState = { files: [], out: null, kind: 'excel' };

  function convertTarget() {
    var r = document.querySelector('input[name="cv-to"]:checked');
    return r ? r.value : 'csv';
  }

  function convertRenderList() {
    var list = $('cv-list');
    list.innerHTML = convertState.files.map(function (p, i) {
      return '<li><div class="frow"><div><div class="fname">' + esc(p.name) + '</div>' +
        '<div class="fmeta">' + humanSize(p.size) + ' · ' + p.sheets.length + ' شيت · ' +
        p.sheets.reduce(function (a, s) { return a + Math.max(0, s.rows.length - 1); }, 0) + ' صف</div></div>' +
        '<button class="rm" type="button" data-remove="' + i + '">شيل</button></div></li>';
    }).join('');

    var allCsv = convertState.files.every(function (p) { return XT.isCsvName(p.name); });
    convertState.kind = allCsv ? 'csv' : 'excel';
    var radios = document.querySelectorAll('input[name="cv-to"]');
    var preferred = allCsv ? 'xlsx' : 'csv';
    var current = document.querySelector('input[name="cv-to"]:checked');
    Array.prototype.forEach.call(radios, function (r) {
      var disabled = allCsv ? r.value !== 'xlsx' : r.value === 'xlsx';
      r.disabled = disabled;
      r.parentElement.style.opacity = disabled ? '.45' : '1';
    });
    if (!current || current.disabled) document.querySelector('input[name="cv-to"][value="' + preferred + '"]').checked = true;
    $('cv-sheetField').hidden = allCsv;
    var sel = $('cv-sheet');
    var first = convertState.files[0];
    if (first && !allCsv) {
      sel.innerHTML = first.sheets.map(function (s, i) { return '<option value="' + i + '">' + esc(s.name) + ' (' + s.rows.length + ' صف)</option>'; }).join('') +
        '<option value="all">كل الشيتات (ZIP)</option>';
    } else if (first) {
      sel.innerHTML = '<option value="all">كل الملفات في ملف واحد</option>';
    }
    $('cv-options').hidden = false;
    convertWhy();
  }

  function convertWhy() {
    var t = convertTarget();
    var n = convertState.files.length;
    var msg = {
      csv: n > 1 ? 'كل ملف هيتحول لملف CSV، والناتج هينزل ZIP.' : 'الشيت المختار هينزل ملف CSV بترميز UTF-8 يفتح عربي صح في Excel.',
      json: 'كل صف هيبقى كائن JSON بمفاتيح من عناوين الأعمدة.',
      xlsx: n > 1 ? 'كل ملف CSV هيبقى شيت في ملف Excel واحد.' : 'ملف CSV هيبقى ملف Excel.'
    }[t];
    $('cv-why').textContent = msg || '';
  }

  function initConvert() {
    bindDrop('cv-drop', 'cv-file', function (files) {
      showErr('cv-error', '');
      readFiles(files, null, function (ok, failed) {
        ok.forEach(function (p) { convertState.files.push(p); });
        if (failed.length) showErr('cv-error', 'مش قادرين نقرا: ' + failed.join('، '));
        convertRenderList();
      });
    });
    $('cv-list').addEventListener('click', function (e) {
      var b = e.target.closest('[data-remove]');
      if (!b) return;
      convertState.files.splice(+b.getAttribute('data-remove'), 1);
      $('cv-results').hidden = true;
      if (!convertState.files.length) { $('cv-options').hidden = true; $('cv-list').innerHTML = ''; return; }
      convertRenderList();
    });
    Array.prototype.forEach.call(document.querySelectorAll('input[name="cv-to"]'), function (r) {
      r.addEventListener('change', function () { segMark(r.name); convertWhy(); });
    });
    $('cv-run').addEventListener('click', function () {
      showErr('cv-error2', '');
      busy('cv-busy', true);
      setTimeout(function () {
        try { convertRun(); } catch (err) { showErr('cv-error2', 'حصلت مشكلة: ' + err.message); }
        busy('cv-busy', false);
      }, 20);
    });
    $('cv-dl').addEventListener('click', function () {
      if (!convertState.out) return;
      download(convertState.out.name, convertState.out.blob);
    });
  }

  function convertRun() {
    var target = convertTarget();
    var files = convertState.files;
    if (!files.length) { showErr('cv-error2', 'اختار ملف الأول.'); return; }
    var enc = new TextEncoder();
    var headerRow = $('cv-headerRow').checked;
    var sel = $('cv-sheet').value;
    var outFiles = [];
    var previewRows = null, firstSheetName = '';

    if (target === 'csv') {
      files.forEach(function (p) {
        var sheets = (sel === 'all' || files.length > 1) ? p.sheets : [p.sheets[+sel]];
        sheets.forEach(function (s) {
          if (!previewRows) { previewRows = s.rows; firstSheetName = s.name; }
          outFiles.push({
            name: XT.safeFileName(p.name.replace(/\.[^.]+$/, '')) + (sheets.length > 1 || files.length > 1 ? ' - ' + XT.safeFileName(s.name) : '') + '.csv',
            data: enc.encode('\uFEFF' + XT.sheetToCsv(s.rows))
          });
        });
      });
      if (outFiles.length === 1) {
        convertState.out = { name: outFiles[0].name, blob: new Blob([outFiles[0].data], { type: 'text/csv;charset=utf-8' }) };
      } else {
        convertState.out = { name: 'تحويل CSV.zip', blob: new Blob([XT.zipStore(outFiles)], { type: 'application/zip' }) };
      }
      $('cv-resSub').textContent = outFiles.length === 1 ? 'ملف CSV واحد جاهز.' : outFiles.length + ' ملف CSV في ZIP.';
    } else if (target === 'json') {
      var single = files.length === 1 && sel !== 'all' && files[0].sheets.length === 1;
      var obj;
      if (single) {
        previewRows = files[0].sheets[0].rows;
        obj = XT.rowsToObjects(previewRows, headerRow);
      } else {
        obj = {};
        files.forEach(function (p) {
          p.sheets.forEach(function (s) {
            if (!previewRows) previewRows = s.rows;
            var key = files.length > 1 ? p.name + ' / ' + s.name : s.name;
            obj[key] = XT.rowsToObjects(s.rows, headerRow);
          });
        });
      }
      var text = JSON.stringify(obj, null, 2);
      convertState.out = { name: 'تحويل JSON.json', blob: new Blob([text], { type: 'application/json;charset=utf-8' }) };
      var count = Array.isArray(obj) ? obj.length : Object.keys(obj).reduce(function (a, k) { return a + obj[k].length; }, 0);
      $('cv-resSub').textContent = count + ' صف اتحول لـ JSON.';
    } else {
      var sheets2 = files.map(function (p) {
        if (!previewRows) previewRows = p.sheets[0].rows;
        return { name: XT.safeFileName(p.name.replace(/\.[^.]+$/, '')), rows: p.sheets[0].rows };
      });
      var wb = XT.wbFromSheets(sheets2);
      convertState.out = {
        name: 'تحويل Excel.xlsx',
        blob: new Blob([new Uint8Array(XT.writeWorkbook(wb))], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
      };
      $('cv-resSub').textContent = sheets2.length + ' شيت في ملف Excel واحد.';
    }

    stats('cv-stats', [
      { value: files.length, label: 'ملف دخل' },
      { value: files.reduce(function (a, p) { return a + p.sheets.length; }, 0), label: 'شيت' },
      { value: convertState.out.name.split('.').pop().toUpperCase(), label: 'صيغة الناتج', good: true }
    ]);
    $('cv-preview').innerHTML = previewTable(previewRows || [], 8, 8);
    $('cv-results').hidden = false;
  }

  /* ================= 5. مقارنة ================= */

  var compareState = { a: null, b: null, result: null };

  function compareFillSheets(which) {
    var p = which === 'a' ? compareState.a : compareState.b;
    var sel = $(which === 'a' ? 'cp-sheet-a' : 'cp-sheet-b');
    if (!p) return;
    sel.innerHTML = p.sheets.map(function (s, i) {
      return '<option value="' + i + '">' + esc(s.name) + ' (' + s.rows.length + ' صف)</option>';
    }).join('');
  }

  function compareFillKeys() {
    var sel = $('cp-key');
    sel.innerHTML = '<option value="">— قارن بالترتيب —</option>';
    if (!compareState.a) return;
    var idx = +$('cp-sheet-a').value || 0;
    var s = compareState.a.sheets[idx];
    if (!s) return;
    var width = XT.maxWidth(s.rows);
    var header = s.rows[0] || [];
    for (var i = 0; i < width; i++) {
      var name = XT.toText(header[i]).trim() || ('عمود ' + (i + 1));
      var o = document.createElement('option');
      o.value = i;
      o.textContent = name;
      sel.appendChild(o);
    }
  }

  function compareSlot(which, files) {
    readFiles(files.slice(0, 1), null, function (ok) {
      if (!ok.length) { showErr('cp-error', 'مش قادرين نقرا الملف ده.'); return; }
      showErr('cp-error', '');
      var p = ok[0];
      if (which === 'a') compareState.a = p; else compareState.b = p;
      $(which === 'a' ? 'cp-a-name' : 'cp-b-name').textContent = p.name;
      $(which === 'a' ? 'cp-a-meta' : 'cp-b-meta').textContent = humanSize(p.size) + ' · ' + p.sheets.length + ' شيت';
      $(which === 'a' ? 'cp-a-pick' : 'cp-b-pick').style.display = 'none';
      $(which === 'a' ? 'cp-a-picked' : 'cp-b-picked').style.display = 'block';
      compareFillSheets(which);
      if (which === 'a') compareFillKeys();
      $('cp-options').hidden = !(compareState.a && compareState.b);
      $('cp-results').hidden = true;
    });
  }

  function initCompare() {
    bindDrop('cp-a-pick', 'cp-a-file', function (files) { compareSlot('a', files); });
    bindDrop('cp-b-pick', 'cp-b-file', function (files) { compareSlot('b', files); });
    ['a', 'b'].forEach(function (w) {
      $(w === 'a' ? 'cp-a-reset' : 'cp-b-reset').addEventListener('click', function () {
        if (w === 'a') compareState.a = null; else compareState.b = null;
        $(w === 'a' ? 'cp-a-pick' : 'cp-b-pick').style.display = 'block';
        $(w === 'a' ? 'cp-a-picked' : 'cp-b-picked').style.display = 'none';
        $('cp-options').hidden = true;
        $('cp-results').hidden = true;
      });
    });
    $('cp-sheet-a').addEventListener('change', compareFillKeys);
    $('cp-run').addEventListener('click', function () {
      showErr('cp-error2', '');
      if (!compareState.a || !compareState.b) { showErr('cp-error2', 'محتاجين الملفين الاتنين.'); return; }
      try {
        var ga = compareState.a.sheets[+$('cp-sheet-a').value || 0].rows;
        var gb = compareState.b.sheets[+$('cp-sheet-b').value || 0].rows;
        var keyVal = $('cp-key').value;
        var res = XT.compareRows(ga, gb, {
          keyIndex: keyVal === '' ? null : +keyVal,
          headerRow: true,
          ignoreSpaces: $('cp-ignoreSpaces').checked,
          ignoreCase: $('cp-ignoreCase').checked
        });
        compareState.result = res;
        compareRender(res, ga, gb);
      } catch (err) {
        showErr('cp-error2', 'حصلت مشكلة: ' + err.message);
      }
    });
    $('cp-dl').addEventListener('click', function () {
      if (!compareState.result) return;
      var ga = compareState.a.sheets[+$('cp-sheet-a').value || 0].rows;
      var gb = compareState.b.sheets[+$('cp-sheet-b').value || 0].rows;
      var wb = XT.compareToWorkbook(compareState.result, ga[0] || [], gb[0] || []);
      download('تقرير الفروق.xlsx', new Uint8Array(XT.writeWorkbook(wb)), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });
  }

  function compareRender(res, ga, gb) {
    $('cp-resSub').textContent = res.mode === 'key'
      ? 'اتقابلوا على عمود «' + res.keyName + '» — ' + res.totalA + ' صف في الأول، ' + res.totalB + ' في التاني.'
      : 'اتقابلوا بالترتيب — ' + res.totalA + ' صف في الأول، ' + res.totalB + ' في التاني.';

    stats('cp-stats', [
      { value: res.changed.length, label: 'صف اتغير' },
      { value: res.added.length, label: 'صف اتضاف' },
      { value: res.removed.length, label: 'صف اتشال' },
      { value: res.same, label: 'صف زي ما هو', good: true }
    ]);

    var html = '';

    if (res.changed.length) {
      var rows = [['الصف / المفتاح', 'العمود', 'قبل', 'بعد']];
      res.changed.slice(0, 60).forEach(function (c) {
        var where = c.key !== undefined ? c.key : ('#' + c.index);
        c.cells.forEach(function (cell) {
          rows.push([where, cell.name, XT.toText(cell.before), XT.toText(cell.after)]);
        });
      });
      html += '<h2 style="margin-top:18px">اللي اتغيّر <span class="hint">— خلية خلية</span></h2>' + tableFromAoA(rows);
      if (res.changed.length > 60) html += '<p class="sub" style="margin-top:6px">بيتعرض أول 60 صف متغير. التقرير الكامل في ملف Excel.</p>';
    }

    function rowsTable(title, list, cls, header) {
      if (!list.length) return '';
      var width = res.columns;
      var names = [];
      for (var i = 0; i < width; i++) names.push(XT.toText(header[i]).trim() || ('عمود ' + (i + 1)));
      var body = '<div class="tblwrap"><table><thead><tr>';
      if (res.mode !== 'key') body += '<th>مكان الصف</th>';
      names.forEach(function (n) { body += '<th>' + esc(n) + '</th>'; });
      body += '</tr></thead><tbody>';
      list.slice(0, 60).forEach(function (r) {
        body += '<tr class="' + cls + '">';
        if (res.mode !== 'key') body += '<td>#' + (r.index) + '</td>';
        for (var i = 0; i < width; i++) body += '<td>' + esc(XT.toText(r.row[i])) + '</td>';
        body += '</tr>';
      });
      return '<h2 style="margin-top:18px">' + esc(title) + ' <span class="hint">(' + list.length + ')</span></h2>' + body + '</tbody></table></div>';
    }

    html += rowsTable('صفوف اتضافت', res.added, 'added', ga[0] || gb[0] || []);
    html += rowsTable('صفوف اتشالت', res.removed, 'removed', ga[0] || gb[0] || []);

    if (!html) html = '<p class="sub" style="margin-top:14px">الملفين متطابقين — مفيش أي فرق.</p>';
    $('cp-tables').innerHTML = html;

    var note = '';
    if (res.duplicateKeys) note = 'في ' + res.duplicateKeys + ' صف بمفتاح مكرر — اتقارن أول واحد بس من كل مفتاح.';
    $('cp-note').textContent = note;
    $('cp-note').hidden = !note;
    $('cp-results').hidden = false;
  }

  /* ================= التشغيل ================= */

  window.__UI = {
    $: $, esc: esc, download: download, stats: stats, previewTable: previewTable, tableFromAoA: tableFromAoA,
    readFiles: readFiles, bindDrop: bindDrop, humanSize: humanSize, segMark: segMark, toArray: toArray, showErr: showErr, busy: busy
  };

  window.addEventListener('hashchange', route);
  document.addEventListener('DOMContentLoaded', function () {
    initClean();
    initMerge();
    initSplit();
    initConvert();
    initCompare();
    segInit();
    if (typeof window.XTUI_INIT === 'function') window.XTUI_INIT();
    if (typeof window.XTUI_INIT2 === 'function') window.XTUI_INIT2();
    if (typeof window.XTUI_INIT3 === 'function') window.XTUI_INIT3();
    if (typeof window.XTUI_INIT4 === 'function') window.XTUI_INIT4();
    if (typeof window.XTUI_INIT5 === 'function') window.XTUI_INIT5();
    if (typeof window.XTUI_INIT6 === 'function') window.XTUI_INIT6();
    if (typeof window.XTUI_INIT7 === 'function') window.XTUI_INIT7();
    if (typeof window.XTUI_INIT8 === 'function') window.XTUI_INIT8();
    if (typeof window.XTUI_INIT9 === 'function') window.XTUI_INIT9();
    route();
  });
})();
/* أدوات إكسل — واجهة التحليل: جدول محوري، تجميع، إحصاءات، رسوم. */
(function () {
  'use strict';

  var U = window.__UI, XT = window.XT, XA = window.XA, XC = window.XC;
  var $ = U.$;

  function fmt(n) { return n === null || n === undefined ? '—' : XC.fmt(n); }

  function source(prefix, onReady) {
    var state = { parsed: null, prefix: prefix };

    function rows() {
      var sel = $(prefix + '-sheet');
      var s = state.parsed && state.parsed.sheets[+sel.value || 0];
      return s ? s.rows : [];
    }

    function fillCols(selectEl, withNone, noneLabel) {
      var r = rows();
      var header = r[0] || [];
      var width = XT.maxWidth(r);
      selectEl.innerHTML = '';
      if (withNone) {
        var o0 = document.createElement('option');
        o0.value = '';
        o0.textContent = noneLabel || 'بدون';
        selectEl.appendChild(o0);
      }
      for (var i = 0; i < width; i++) {
        var name = XT.toText(header[i]).replace(/\s+/g, ' ').trim() || ('عمود ' + (i + 1));
        var o = document.createElement('option');
        o.value = i;
        o.textContent = name;
        selectEl.appendChild(o);
      }
    }

    U.bindDrop(prefix + '-drop', prefix + '-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { document.getElementById(prefix + '-error').textContent = 'مش قادرين نقرا الملف ده.'; document.getElementById(prefix + '-error').style.display = 'block'; return; }
        state.parsed = ok[0];
        $(prefix + '-error').style.display = 'none';
        $(prefix + '-fname').textContent = state.parsed.name;
        $(prefix + '-fmeta').textContent = U.humanSize(state.parsed.size) + ' · ' + state.parsed.sheets.length + ' شيت';
        $(prefix + '-drop').hidden = true;
        $(prefix + '-filebox').style.display = 'flex';
        var sel = $(prefix + '-sheet');
        sel.innerHTML = state.parsed.sheets.map(function (s, i) {
          return '<option value="' + i + '">' + U.esc(s.name) + ' (' + Math.max(0, s.rows.length - 1) + ' صف)</option>';
        }).join('');
        $(prefix + '-options').hidden = false;
        onReady(state, fillCols, rows);
      });
    });

    $(prefix + '-sheet').addEventListener('change', function () { onReady(state, fillCols, rows); });
    $(prefix + '-reset').addEventListener('click', function () {
      state.parsed = null;
      $(prefix + '-drop').hidden = false;
      $(prefix + '-filebox').style.display = 'none';
      $(prefix + '-options').hidden = true;
      var res = $(prefix + '-results');
      if (res) res.hidden = true;
    });

    return { rows: rows, state: state };
  }

  function chartKind(prefix) {
    var r = document.querySelector('input[name="' + prefix + '-ctype"]:checked');
    return r ? r.value : 'bar';
  }

  function drawChart(el, kind, labels, values, title) {
    if (!labels.length) { el.innerHTML = '<p class="sub">مفيش بيانات كفاية للرسم.</p>'; return; }
    var svg = kind === 'pie' ? XC.pie(labels, values, { title: title })
      : kind === 'line' ? XC.line(labels, values, { title: title })
        : XC.bar(labels, values, { title: title });
    el.innerHTML = svg;
  }

  function downloadSvg(el, name) {
    var svg = el.querySelector('svg');
    if (!svg) return;
    U.download(name + '.svg', '<?xml version="1.0" encoding="UTF-8"?>\n' + svg.outerHTML, 'image/svg+xml;charset=utf-8');
  }

  function downloadXlsx(name, aoa, sheetName) {
    var wb = XT.wbFromSheets([{ name: sheetName || 'النتيجة', rows: aoa }]);
    U.download(name + '.xlsx', new Uint8Array(XT.writeWorkbook(wb)), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  }

  /* ---------- جدول محوري ---------- */

  function initPivot() {
    var src = source('pv', function (state, fillCols, rows) {
      fillCols($('pv-rows'), false);
      fillCols($('pv-cols'), true, 'بدون (عمود واحد)');
      fillCols($('pv-value'), false);
    });
    var out = null;

    function render() {
      var kind = chartKind('pv');
      drawChart($('pv-chart'), kind, out.rowKeys, out.rowTotals.map(function (v) { return v || 0; }), 'إجمالي ' + out.rowName);
    }

    $('pv-run').addEventListener('click', function () {
      var rows = src.rows();
      if (!rows.length) return;
      try {
        out = XA.pivotTable(rows, {
          rowIndex: +$('pv-rows').value || 0,
          colIndex: $('pv-cols').value === '' ? null : +$('pv-cols').value,
          valueIndex: +$('pv-value').value || 0,
          agg: $('pv-agg').value
        });
      } catch (e) {
        $('pv-error2').textContent = 'حصلت مشكلة: ' + e.message;
        $('pv-error2').style.display = 'block';
        return;
      }
      $('pv-error2').style.display = 'none';
      var aoa = XA.pivotToAoa(out);
      var head = '<tr><th>' + U.esc(out.rowName) + '</th>' + out.colKeys.map(function (c) { return '<th>' + U.esc(c) + '</th>'; }).join('') + '<th>الإجمالي</th></tr>';
      var body = out.rowKeys.map(function (rk, i) {
        return '<tr><td>' + U.esc(rk) + '</td>' + out.cells[i].map(function (v) { return '<td>' + U.esc(fmt(v)) + '</td>'; }).join('') +
          '<td><b>' + U.esc(fmt(out.rowTotals[i])) + '</b></td></tr>';
      }).join('');
      var foot = '<tr><td><b>الإجمالي</b></td>' + out.colTotals.map(function (v) { return '<td><b>' + U.esc(fmt(v)) + '</b></td>'; }).join('') +
        '<td><b>' + U.esc(fmt(out.grand)) + '</b></td></tr>';
      $('pv-table').innerHTML = '<div class="tblwrap"><table><thead>' + head + '</thead><tbody>' + body + foot + '</tbody></table></div>';
      $('pv-sub').textContent = out.aggLabel + ' ' + (out.valueName || '') + ' حسب ' + out.rowName +
        (out.colName ? ' × ' + out.colName : '') + ' — عدد الصفوف في الجدول: ' + out.rowKeys.length + '، وعدد صفوف الملف: ' + out.rows + '.';
      $('pv-results').hidden = false;
      render();
      window.__pvAoa = aoa;
    });

    Array.prototype.forEach.call(document.querySelectorAll('input[name="pv-ctype"]'), function (r) {
      r.addEventListener('change', function () { if (out) render(); });
    });
    $('pv-dl').addEventListener('click', function () {
      if (out) downloadXlsx('جدول محوري', window.__pvAoa || XA.pivotToAoa(out), 'محوري');
    });
    $('pv-dlsvg').addEventListener('click', function () { downloadSvg($('pv-chart'), 'جدول-محوري'); });
  }

  /* ---------- تجميع ---------- */

  function initGroup() {
    var src = source('gp', function (state, fillCols) {
      fillCols($('gp-key'), false);
      fillCols($('gp-value'), true, 'بدون (عدد الصفوف بس)');
    });
    var out = null;

    function selectedAggs() {
      return Array.prototype.slice.call(document.querySelectorAll('input[name="gp-agg"]:checked')).map(function (i) { return i.value; });
    }

    function render() {
      var aggs = out.aggs;
      var values = out.groups.map(function (g) {
        var v = g.sum !== undefined && g.sum !== null ? g.sum : g.count;
        return v || 0;
      });
      drawChart($('gp-chart'), chartKind('gp'), out.groups.map(function (g) { return g.key; }), values,
        out.aggs.indexOf('sum') >= 0 ? 'المجموع' : 'العدد');
    }

    $('gp-run').addEventListener('click', function () {
      var rows = src.rows();
      if (!rows.length) return;
      var aggs = selectedAggs();
      if (!aggs.length) { $('gp-error2').textContent = 'اختار عملية واحدة على الأقل.'; $('gp-error2').style.display = 'block'; return; }
      try {
        out = XA.groupBy(rows, {
          keyIndex: +$('gp-key').value || 0,
          valueIndex: $('gp-value').value === '' ? null : +$('gp-value').value,
          aggs: aggs
        });
      } catch (e) {
        $('gp-error2').textContent = 'حصلت مشكلة: ' + e.message;
        $('gp-error2').style.display = 'block';
        return;
      }
      $('gp-error2').style.display = 'none';
      var head = '<tr><th>' + U.esc(out.keyName) + '</th>' + out.aggs.map(function (a) { return '<th>' + U.esc(XA.AGGS[a]) + '</th>'; }).join('') + '<th>عدد الصفوف</th></tr>';
      var body = out.groups.map(function (g) {
        return '<tr><td>' + U.esc(g.key) + '</td>' + out.aggs.map(function (a) { return '<td>' + U.esc(fmt(g[a])) + '</td>'; }).join('') +
          '<td>' + g.rows + '</td></tr>';
      }).join('');
      var foot = '<tr><td><b>الإجمالي</b></td>' + out.aggs.map(function (a) { return '<td><b>' + U.esc(fmt(out.totals[a])) + '</b></td>'; }).join('') +
        '<td><b>' + out.totals.rows + '</b></td></tr>';
      $('gp-table').innerHTML = '<div class="tblwrap"><table><thead>' + head + '</thead><tbody>' + body + foot + '</tbody></table></div>';
      $('gp-sub').textContent = 'عدد المجموعات: ' + out.groups.length + ' — صفوف الملف: ' + out.rows + ' — ' +
        (out.valueName ? 'القيمة: ' + out.valueName + '، ' : '') + 'التجميع على ' + out.keyName + '.';
      $('gp-results').hidden = false;
      render();
      window.__gpAoa = XA.groupToAoa(out);
    });

    Array.prototype.forEach.call(document.querySelectorAll('input[name="gp-ctype"]'), function (r) {
      r.addEventListener('change', function () { if (out) render(); });
    });
    $('gp-dl').addEventListener('click', function () {
      if (out) downloadXlsx('تجميع حسب عمود', window.__gpAoa || XA.groupToAoa(out), 'تجميع');
    });
    $('gp-dlsvg').addEventListener('click', function () { downloadSvg($('gp-chart'), 'تجميع'); });
  }

  /* ---------- إحصاءات ---------- */

  function initStats() {
    var src = source('st', function (state, fillCols) {
      fillCols($('st-col'), false);
      var sel = $('st-col');
      var o = document.createElement('option');
      o.value = 'all';
      o.textContent = 'كل الأعمدة';
      sel.insertBefore(o, sel.firstChild);
    });
    var out = null;

    $('st-run').addEventListener('click', function () {
      var rows = src.rows();
      if (!rows.length) return;
      var v = $('st-col').value;
      out = v === 'all' ? XA.allStats(rows) : [XA.columnStats(rows, +v)];
      var head = '<tr><th>العمود</th><th>صفوف</th><th>فاضي</th><th>قيم مختلفة</th><th>قيم رقمية</th><th>مجموع</th><th>متوسط</th><th>وسيط</th><th>أصغر</th><th>أكبر</th><th>انحراف معياري</th></tr>';
      var body = out.map(function (s) {
        return '<tr><td><b>' + U.esc(s.name) + '</b></td><td>' + s.rows + '</td><td>' + s.blanks + '</td><td>' + s.distinct + '</td><td>' + s.numeric + '</td>' +
          '<td>' + U.esc(fmt(s.sum)) + '</td><td>' + U.esc(fmt(s.mean)) + '</td><td>' + U.esc(fmt(s.median)) + '</td><td>' + U.esc(fmt(s.min)) + '</td><td>' + U.esc(fmt(s.max)) + '</td><td>' + U.esc(fmt(s.stdev)) + '</td></tr>';
      }).join('');
      $('st-table').innerHTML = '<div class="tblwrap"><table><thead>' + head + '</thead><tbody>' + body + '</tbody></table></div>';
      var single = out.length === 1 ? out[0] : null;
      if (single && single.top.length) {
        var trs = single.top.map(function (t) {
          return '<tr><td>' + U.esc(t.value) + '</td><td>' + t.count + '</td></tr>';
        }).join('');
        $('st-top').innerHTML = '<h2 style="margin-top:18px">أكتر القيم تكرارًا في «' + U.esc(single.name) + '»</h2>' +
          '<div class="tblwrap"><table><thead><tr><th>القيمة</th><th>مرات التكرار</th></tr></thead><tbody>' + trs + '</tbody></table></div>';
      } else {
        $('st-top').innerHTML = '';
      }
      $('st-sub').textContent = out.length + ' عمود — ' + (out[0] ? out[0].rows : 0) + ' صف.';
      $('st-results').hidden = false;
      window.__stAoa = XA.statsToAoa(out);
    });

    $('st-dl').addEventListener('click', function () {
      if (out) downloadXlsx('إحصاءات', window.__stAoa || XA.statsToAoa(out), 'إحصاءات');
    });
  }

  /* ---------- رسوم بيانية ---------- */

  function initChart() {
    var src = source('ch', function (state, fillCols) {
      fillCols($('ch-cat'), false);
      fillCols($('ch-value'), false);
    });
    var last = null;

    function render() {
      if (!last) return;
      drawChart($('ch-canvas'), chartKind('ch'), last.labels, last.values, last.title);
    }

    $('ch-run').addEventListener('click', function () {
      var rows = src.rows();
      if (!rows.length) return;
      var agg = $('ch-agg').value;
      var limit = +$('ch-limit').value || 15;
      var res = XA.groupBy(rows, { keyIndex: +$('ch-cat').value || 0, valueIndex: +$('ch-value').value || 0, aggs: [agg] });
      var list = res.groups.slice(0, limit);
      last = {
        labels: list.map(function (g) { return g.key; }),
        values: list.map(function (g) { return (g[agg] === undefined || g[agg] === null) ? 0 : g[agg]; }),
        title: XA.AGGS[agg] + ' ' + res.valueName + ' حسب ' + res.keyName
      };
      render();
      var head = '<tr><th>' + U.esc(res.keyName) + '</th><th>' + U.esc(XA.AGGS[agg]) + '</th><th>عدد الصفوف</th></tr>';
      var body = list.map(function (g) {
        return '<tr><td>' + U.esc(g.key) + '</td><td>' + U.esc(fmt(g[agg])) + '</td><td>' + g.rows + '</td></tr>';
      }).join('');
      $('ch-table').innerHTML = '<div class="tblwrap"><table><thead>' + head + '</thead><tbody>' + body + '</tbody></table></div>';
      $('ch-sub').textContent = last.title + ' — التصنيفات المعروضة: ' + list.length + ' من ' + res.groups.length + '.';
      $('ch-results').hidden = false;
    });

    Array.prototype.forEach.call(document.querySelectorAll('input[name="ch-ctype"]'), function (r) {
      r.addEventListener('change', render);
    });
    $('ch-dlsvg').addEventListener('click', function () { downloadSvg($('ch-canvas'), 'رسم-بياني'); });
  }

  window.XTUI_INIT = function () {
    initPivot();
    initGroup();
    initStats();
    initChart();
  };
})();
/* أدوات إكسل — واجهة أدوات الأعمدة: تقسيم عمود، دمج أعمدة، تصحيح أنواع، توحيد تواريخ. */
(function () {
  'use strict';

  var U = window.__UI, XT = window.XT, XTR = window.XTR;
  var $ = U.$;

  var MODES = {
    splitcol: { title: 'تقسيم عمود لأعمدة', sub: 'عمود فيه أكتر من قيمة (اسم كامل، عنوان، كود) يتحول لأعمدة منفصلة بالفاصل اللي تختاره.' },
    joincols: { title: 'دمج أعمدة', sub: 'عمودين أو أكتر يتجمعوا في عمود واحد بفاصل تختاره.' },
    types: { title: 'تصحيح أنواع البيانات', sub: 'أرقام وتواريخ مكتوبة كنص تتحول لنوعها الصح، مع حماية الأكواد وأرقام الموبايل.' },
    dates: { title: 'توحيد التواريخ', sub: 'كل التواريخ في العمود تبقى بصيغة واحدة، مهما كان شكلها الأصلي.' }
  };

  var state = { parsed: null, mode: 'splitcol', out: null };

  function rows() {
    var s = state.parsed && state.parsed.sheets[+$('clx-sheet').value || 0];
    return s ? s.rows : [];
  }

  function fillColumns() {
    var r = rows();
    var header = r[0] || [];
    var width = XT.maxWidth(r);
    var sel = $('clx-col');
    sel.innerHTML = '';
    var multi = $('clx-cols');
    multi.innerHTML = '';
    for (var i = 0; i < width; i++) {
      var name = XT.toText(header[i]).replace(/\s+/g, ' ').trim() || ('عمود ' + (i + 1));
      var o = document.createElement('option');
      o.value = i; o.textContent = name;
      sel.appendChild(o);
      var lab = document.createElement('label');
      lab.innerHTML = '<input type="checkbox" value="' + i + '"> ' + U.esc(name);
      multi.appendChild(lab);
    }
  }

  function applyMode(mode) {
    state.mode = MODES[mode] ? mode : 'splitcol';
    var m = MODES[state.mode];
    $('clx-title').textContent = m.title;
    $('clx-sub').textContent = m.sub;
    $('clx-split-opts').hidden = state.mode !== 'splitcol';
    $('clx-join-opts').hidden = state.mode !== 'joincols';
    $('clx-types-opts').hidden = state.mode !== 'types';
    $('clx-dates-opts').hidden = state.mode !== 'dates';
    $('clx-colField').hidden = state.mode === 'joincols' || ((state.mode === 'types' || state.mode === 'dates') && scopeOf() === 'all');
    $('clx-colsField').hidden = state.mode !== 'joincols';
    $('clx-results').hidden = true;
  }

  function scopeOf() {
    if (state.mode === 'types') return $('clx-scope').value;
    if (state.mode === 'dates') return $('clx-dateScope').value;
    return 'one';
  }

  function separator() {
    var v = $('clx-sep').value;
    if (v === 'custom') return $('clx-sepCustom').value;
    return v === '\\t' ? '\t' : v;
  }

  function init() {
    U.bindDrop('clx-drop', 'clx-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { U.showErr('clx-error', 'مش قادرين نقرا الملف ده.'); return; }
        state.parsed = ok[0];
        U.showErr('clx-error', '');
        $('clx-fname').textContent = state.parsed.name;
        $('clx-fmeta').textContent = U.humanSize(state.parsed.size) + ' · ' + state.parsed.sheets.length + ' شيت';
        $('clx-drop').hidden = true;
        $('clx-filebox').style.display = 'flex';
        $('clx-sheet').innerHTML = state.parsed.sheets.map(function (s, i) {
          return '<option value="' + i + '">' + U.esc(s.name) + ' (' + Math.max(0, s.rows.length - 1) + ' صف)</option>';
        }).join('');
        $('clx-options').hidden = false;
        fillColumns();
        applyMode(state.mode);
      });
    });

    $('clx-sheet').addEventListener('change', fillColumns);
    $('clx-reset').addEventListener('click', function () {
      state.parsed = null;
      $('clx-drop').hidden = false;
      $('clx-filebox').style.display = 'none';
      $('clx-options').hidden = true;
      $('clx-results').hidden = true;
    });
    $('clx-sep').addEventListener('change', function () {
      $('clx-sepCustomField').hidden = $('clx-sep').value !== 'custom';
    });
    ['clx-scope', 'clx-dateScope'].forEach(function (id) {
      $(id).addEventListener('change', function () { applyMode(state.mode); });
    });

    $('clx-run').addEventListener('click', function () {
      var r = rows();
      if (!r.length) return;
      var res;
      try {
        if (state.mode === 'splitcol') {
          res = XTR.splitColumn(r, { colIndex: +$('clx-col').value || 0, sep: separator(), maxParts: +$('clx-max').value || 0, dropOriginal: $('clx-dropOriginal').checked });
          U.stats('clx-stats', [
            { value: res.report.columns, label: 'أعمدة جديدة', good: true },
            { value: res.report.rows, label: 'صف' },
            { value: res.report.names.length, label: 'عناوين اتضافت' }
          ]);
          $('clx-resSub').textContent = 'اتقسم «' + res.report.source + '» على ' + res.report.columns + ' أعمدة.';
        } else if (state.mode === 'joincols') {
          var cols = Array.prototype.slice.call(document.querySelectorAll('#clx-cols input:checked')).map(function (i) { return +i.value; });
          if (cols.length < 2) { U.showErr('clx-error2', 'اختار عمودين على الأقل للدمج.'); return; }
          res = XTR.joinColumns(r, { cols: cols, sep: $('clx-joinSep').value, name: $('clx-joinName').value || 'مدموج', dropOriginals: $('clx-joinDrop').checked });
          U.stats('clx-stats', [
            { value: res.report.columns, label: 'أعمدة دخلت' },
            { value: res.report.joined, label: 'صف اتملّى', good: true }
          ]);
          $('clx-resSub').textContent = 'اتدمجت ' + res.report.columns + ' أعمدة في عمود «' + res.report.name + '».';
        } else if (state.mode === 'types') {
          var scope = scopeOf();
          res = XTR.fixTypes(r, {
            cols: scope === 'all' ? null : [+$('clx-col').value || 0],
            numbers: $('clx-doNumbers').checked,
            dates: $('clx-doDates').checked,
            dateFormat: $('clx-typesFormat').value
          });
          U.stats('clx-stats', [
            { value: res.report.numbers, label: 'خلية بقت رقم', good: true },
            { value: res.report.dates, label: 'تاريخ اتوحد' },
            { value: res.report.skippedNumbers, label: 'خلية اتسابت زي ما هي' }
          ]);
          $('clx-resSub').textContent = scope === 'all' ? 'على كل الأعمدة.' : 'على العمود المختار.';
        } else {
          var scope2 = scopeOf();
          res = XTR.normalizeDates(r, {
            cols: scope2 === 'all' ? null : [+$('clx-col').value || 0],
            format: $('clx-dateFormat').value
          });
          U.stats('clx-stats', [
            { value: res.report.changed, label: 'تاريخ اتغيّر', good: true },
            { value: r.length - 1, label: 'صف' }
          ]);
          $('clx-resSub').textContent = res.report.changed
            ? 'أمثلة: ' + res.report.examples.map(function (e) { return e.before + ' → ' + e.after; }).join(' · ')
            : 'كل التواريخ أصلاً بصيغة واحدة.';
        }
      } catch (e) {
        U.showErr('clx-error2', 'حصلت مشكلة: ' + e.message);
        return;
      }
      U.showErr('clx-error2', '');
      state.out = res.rows;
      $('clx-preview').innerHTML = U.previewTable(res.rows, 8, 8);
      $('clx-results').hidden = false;
    });

    $('clx-dl').addEventListener('click', function () {
      if (!state.out) return;
      var wb = XT.wbFromSheets([{ name: state.parsed.sheets[+$('clx-sheet').value || 0].name, rows: state.out }]);
      U.download('ناتج - ' + MODES[state.mode].title + '.xlsx', new Uint8Array(XT.writeWorkbook(wb)),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });
  }

  window.XTUI_INIT2 = function (routeName) {
    init();
    if (MODES[routeName]) applyMode(routeName);
  };
  window.XTR_MODE = applyMode;
})();
/* أدوات إكسل — شيتات (دمج/سحب)، نسخة طباعة، مقارنة شيتين. */
(function () {
  'use strict';

  var U = window.__UI, XT = window.XT;
  var $ = U.$;
  var state = { sh: { parsed: null, mode: 'mergesheets' }, pr: { parsed: null }, cs: { parsed: null } };

  function sheetRows(parsed, idx) {
    var s = parsed && parsed.sheets[idx];
    return s ? s.rows : [];
  }

  function fillSheetSelect(sel, parsed) {
    sel.innerHTML = parsed.sheets.map(function (s, i) {
      return '<option value="' + i + '">' + U.esc(s.name) + ' (' + Math.max(0, s.rows.length - 1) + ' صف)</option>';
    }).join('');
  }

  /* ---------- دمج شيتات / سحب شيت ---------- */

  var SH_MODES = {
    mergesheets: { title: 'دمج شيتات', sub: 'شيتات ملف واحد في شيت واحد، صفوف فوق بعض والأعمدة بتتطابق بالاسم.' },
    extract: { title: 'سحب شيت', sub: 'اطلع شيت واحد أو أكتر من ملف كبير في ملف لوحده.' }
  };

  function applyShMode(mode) {
    state.sh.mode = SH_MODES[mode] ? mode : 'mergesheets';
    $('sh-title').textContent = SH_MODES[state.sh.mode].title;
    $('sh-sub').textContent = SH_MODES[state.sh.mode].sub;
    $('sh-merge-opts').hidden = state.sh.mode !== 'mergesheets';
    $('sh-results').hidden = true;
  }

  function initSheets() {
    U.bindDrop('sh-drop', 'sh-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { U.showErr('sh-error', 'مش قادرين نقرا الملف ده.'); return; }
        state.sh.parsed = ok[0];
        U.showErr('sh-error', '');
        $('sh-fname').textContent = ok[0].name;
        $('sh-fmeta').textContent = U.humanSize(ok[0].size) + ' · ' + ok[0].sheets.length + ' شيت';
        $('sh-drop').hidden = true;
        $('sh-filebox').style.display = 'flex';
        $('sh-sheets').innerHTML = ok[0].sheets.map(function (s, i) {
          return '<label><input type="checkbox" value="' + i + '"' + (i === 0 ? ' checked' : '') + '> ' + U.esc(s.name) + '</label>';
        }).join('');
        $('sh-options').hidden = false;
        applyShMode(state.sh.mode);
      });
    });
    $('sh-reset').addEventListener('click', function () {
      state.sh.parsed = null;
      $('sh-drop').hidden = false; $('sh-filebox').style.display = 'none';
      $('sh-options').hidden = true; $('sh-results').hidden = true;
    });

    $('sh-run').addEventListener('click', function () {
      var p = state.sh.parsed;
      if (!p) return;
      var picked = Array.prototype.slice.call(document.querySelectorAll('#sh-sheets input:checked')).map(function (i) { return +i.value; });
      if (!picked.length) { U.showErr('sh-error2', 'اختار شيت واحد على الأقل.'); return; }
      U.showErr('sh-error2', '');
      var base = p.name.replace(/\.[^.]+$/, '');
      if (state.sh.mode === 'extract') {
        var files = picked.map(function (i) {
          var wb = XT.wbFromSheets([{ name: p.sheets[i].name, rows: p.sheets[i].rows }]);
          return { name: XT.safeFileName(p.sheets[i].name) + '.xlsx', data: new Uint8Array(XT.writeWorkbook(wb)) };
        });
        state.sh.out = files.length === 1
          ? { name: files[0].name, blob: new Blob([files[0].data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }) }
          : { name: base + ' - شيتات.zip', blob: new Blob([XT.zipStore(files)], { type: 'application/zip' }) };
        U.stats('sh-stats', [{ value: picked.length, label: 'شيت اتسحب', good: true }, { value: files.length, label: 'ملف' }]);
        $('sh-resSub').textContent = files.length === 1 ? 'ملف واحد جاهز.' : files.length + ' ملفات في ZIP.';
        $('sh-preview').innerHTML = U.previewTable(sheetRows(p, picked[0]), 8, 8);
      } else {
        var res = XT.mergeSheets([{ fileName: p.name, sheets: picked.map(function (i) { return { name: p.sheets[i].name, rows: p.sheets[i].rows }; }) }],
          { mode: 'append', headerRow: $('sh-headerRow').checked, addSource: $('sh-addSource').checked });
        state.sh.out = { name: base + ' - شيت واحد.xlsx', blob: new Blob([new Uint8Array(XT.writeWorkbook(res.wb))], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }) };
        U.stats('sh-stats', [{ value: picked.length, label: 'شيت دخل' }, { value: res.report.totalRows, label: 'صف في الناتج', good: true }, { value: res.report.columns.length, label: 'عمود' }]);
        $('sh-resSub').textContent = picked.length + ' شيت اتجمعوا في شيت واحد.';
        $('sh-preview').innerHTML = U.previewTable(XT.gridFromSheet(res.wb.Sheets[res.wb.SheetNames[0]]), 8, 8);
      }
      $('sh-results').hidden = false;
    });
    $('sh-dl').addEventListener('click', function () { if (state.sh.out) U.download(state.sh.out.name, state.sh.out.blob); });
  }

  /* ---------- نسخة طباعة ---------- */

  function printHtml(rows, opts) {
    var header = opts.header ? rows[0] : null;
    var body = opts.header ? rows.slice(1) : rows;
    var esc = U.esc;
    var h = '<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><title>' + esc(opts.title || 'طباعة') + '</title>' +
      '<style>@page{size:A4 ' + opts.orient + ';margin:10mm}' +
      'body{font-family:"Segoe UI",Tahoma,sans-serif;color:#12211d;margin:0}' +
      'h1{font-size:15pt;margin:0 0 8px}' +
      'table{width:100%;border-collapse:collapse;font-size:' + opts.size + 'pt}' +
      'th,td{border:1px solid #b9c9c3;padding:3px 5px;text-align:right;vertical-align:top}' +
      'thead{display:table-header-group}th{background:#e7f4f0}' +
      'tr{page-break-inside:avoid}' +
      '.meta{font-size:8pt;color:#5c6b66;margin-bottom:6px}</style></head><body>' +
      (opts.title ? '<h1>' + esc(opts.title) + '</h1>' : '') +
      '<div class="meta">' + esc(opts.meta || '') + '</div><table>';
    if (header) h += '<thead><tr>' + header.map(function (c) { return '<th>' + esc(XT.toText(c)) + '</th>'; }).join('') + '</tr></thead>';
    h += '<tbody>';
    body.forEach(function (r) {
      h += '<tr>' + r.map(function (c) { return '<td>' + esc(XT.toText(c)) + '</td>'; }).join('') + '</tr>';
    });
    h += '</tbody></table></body></html>';
    return h;
  }

  function printDoc(html) {
    var frame = document.getElementById('print-frame');
    if (!frame) {
      frame = document.createElement('iframe');
      frame.id = 'print-frame';
      frame.setAttribute('aria-hidden', 'true');
      frame.style.cssText = 'position:fixed;left:-9999px;top:0;width:0;height:0;border:0';
      document.body.appendChild(frame);
    }
    var doc = frame.contentWindow.document;
    doc.open(); doc.write(html); doc.close();
    setTimeout(function () {
      try { frame.contentWindow.focus(); frame.contentWindow.print(); }
      catch (e) {
        var w = window.open('', '_blank');
        if (w) { w.document.open(); w.document.write(html); w.document.close(); }
        else U.showErr('pr-error2', 'المتصفح منع الطباعة — افتح الصفحة على الكمبيوتر أو اسمح بالنوافذ المنبثقة.');
      }
    }, 350);
  }

  function initPrint() {
    U.bindDrop('pr-drop', 'pr-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { U.showErr('pr-error', 'مش قادرين نقرا الملف ده.'); return; }
        state.pr.parsed = ok[0];
        U.showErr('pr-error', '');
        $('pr-fname').textContent = ok[0].name;
        $('pr-fmeta').textContent = U.humanSize(ok[0].size) + ' · ' + ok[0].sheets.length + ' شيت';
        $('pr-drop').hidden = true;
        $('pr-filebox').style.display = 'flex';
        fillSheetSelect($('pr-sheet'), ok[0]);
        $('pr-options').hidden = false;
      });
    });
    $('pr-reset').addEventListener('click', function () {
      state.pr.parsed = null;
      $('pr-drop').hidden = false; $('pr-filebox').style.display = 'none';
      $('pr-options').hidden = true; $('pr-results').hidden = true;
    });
    $('pr-run').addEventListener('click', function () {
      var p = state.pr.parsed;
      if (!p) return;
      var idx = +$('pr-sheet').value || 0;
      var rows = sheetRows(p, idx);
      if (!rows.length) { U.showErr('pr-error2', 'الشيت فاضي.'); return; }
      U.showErr('pr-error2', '');
      var title = $('pr-title').value.trim();
      var html = printHtml(rows, {
        header: $('pr-header').checked,
        orient: $('pr-orient').value,
        size: $('pr-size').value,
        title: title,
        meta: p.name + ' — ' + p.sheets[idx].name + ' — ' + Math.max(0, rows.length - 1) + ' صف'
      });
      state.pr.html = html;
      printDoc(html);
      $('pr-resSub').textContent = 'اتجهزت نسخة طباعة لشيت «' + p.sheets[idx].name + '» — ' + Math.max(0, rows.length - 1) + ' صف و' + XT.maxWidth(rows) + ' عمود.';
      $('pr-preview').innerHTML = U.previewTable(rows, 6, 8);
      $('pr-results').hidden = false;
    });
  }

  /* ---------- مقارنة شيتين ---------- */

  function initCompareSheets() {
    U.bindDrop('cs-drop', 'cs-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { U.showErr('cs-error', 'مش قادرين نقرا الملف ده.'); return; }
        state.cs.parsed = ok[0];
        U.showErr('cs-error', '');
        $('cs-fname').textContent = ok[0].name;
        $('cs-fmeta').textContent = U.humanSize(ok[0].size) + ' · ' + ok[0].sheets.length + ' شيت';
        $('cs-drop').hidden = true;
        $('cs-filebox').style.display = 'flex';
        fillSheetSelect($('cs-sheet-a'), ok[0]);
        fillSheetSelect($('cs-sheet-b'), ok[0]);
        if (ok[0].sheets.length > 1) $('cs-sheet-b').value = '1';
        fillKey();
        $('cs-options').hidden = false;
      });
    });
    $('cs-reset').addEventListener('click', function () {
      state.cs.parsed = null;
      $('cs-drop').hidden = false; $('cs-filebox').style.display = 'none';
      $('cs-options').hidden = true; $('cs-results').hidden = true;
    });
    function fillKey() {
      var p = state.cs.parsed;
      var sel = $('cs-key');
      sel.innerHTML = '<option value="">— قارن بالترتيب —</option>';
      if (!p) return;
      var rows = sheetRows(p, +$('cs-sheet-a').value || 0);
      var header = rows[0] || [];
      var width = XT.maxWidth(rows);
      for (var i = 0; i < width; i++) {
        var o = document.createElement('option');
        o.value = i;
        o.textContent = XT.toText(header[i]).trim() || ('عمود ' + (i + 1));
        sel.appendChild(o);
      }
    }
    $('cs-sheet-a').addEventListener('change', fillKey);
    $('cs-run').addEventListener('click', function () {
      var p = state.cs.parsed;
      if (!p) return;
      var ga = sheetRows(p, +$('cs-sheet-a').value || 0);
      var gb = sheetRows(p, +$('cs-sheet-b').value || 0);
      var keyVal = $('cs-key').value;
      var res = XT.compareRows(ga, gb, {
        keyIndex: keyVal === '' ? null : +keyVal,
        headerRow: true,
        ignoreSpaces: $('cs-ignoreSpaces').checked,
        ignoreCase: true
      });
      state.cs.res = res; state.cs.ga = ga; state.cs.gb = gb;
      U.stats('cs-stats', [
        { value: res.changed.length, label: 'صف اتغير' },
        { value: res.added.length, label: 'صف اتضاف' },
        { value: res.removed.length, label: 'صف اتشال' },
        { value: res.same, label: 'زي ما هو', good: true }
      ]);
      $('cs-resSub').textContent = 'الشيت الأول: ' + res.totalA + ' صف — التاني: ' + res.totalB + ' صف' + (res.mode === 'key' ? ' — المفتاح: ' + res.keyName : ' — بالترتيب') + '.';
      var html = '';
      if (res.changed.length) {
        var rows = [['الصف / المفتاح', 'العمود', 'قبل', 'بعد']];
        res.changed.slice(0, 50).forEach(function (c) {
          var where = c.key !== undefined ? c.key : ('#' + c.index);
          c.cells.forEach(function (cell) { rows.push([where, cell.name, XT.toText(cell.before), XT.toText(cell.after)]); });
        });
        html += '<h2 style="margin-top:16px">اللي اتغيّر</h2>' + U.tableFromAoA(rows);
      }
      if (!html) html = '<p class="sub" style="margin-top:12px">الشيتين متطابقين.</p>';
      $('cs-tables').innerHTML = html;
      $('cs-results').hidden = false;
    });
    $('cs-dl').addEventListener('click', function () {
      if (!state.cs.res) return;
      var wb = XT.compareToWorkbook(state.cs.res, state.cs.ga[0] || [], state.cs.gb[0] || []);
      U.download('تقرير فروق الشيتين.xlsx', new Uint8Array(XT.writeWorkbook(wb)), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });
  }

  window.XTUI_INIT3 = function () {
    initSheets();
    initPrint();
    initCompareSheets();
  };
  window.XTSH_MODE = applyShMode;
})();
/* أدوات إكسل — تصفية وفرز، VLOOKUP، عدّ التكرار، لوحة مؤشرات، تنسيق شرطي، ملخص. */
(function () {
  'use strict';

  var U = window.__UI, XT = window.XT, XA = window.XA, XE = window.XE, XC = window.XC;
  var $ = U.$;

  var MODES = {
    filter: { title: 'تصفية وفرز', sub: 'اختار شرط واحد أو أكتر، وترتيب حسب عمود — والناتج ملف نضيف.' },
    lookup: { title: 'بديل VLOOKUP', sub: 'هات قيمة من ملف تاني بالمفتاح: عندك كود وهات اسمه أو سعره، من غير معادلات.' },
    freq: { title: 'عدّ التكرار', sub: 'كل قيمة في العمود ظهرت كام مرة، ونسبتها من الإجمالي.' },
    dash: { title: 'لوحة مؤشرات', sub: 'أرقام أساسية ورسم وتوب 5 من عمود تصنيف وعمود قيمة.' },
    cond: { title: 'تنسيق شرطي', sub: 'لوّن الصفوف اللي تحقق شرط، ونزّل نسخة فيها عمود تمييز.' },
    summary: { title: 'ملخص تلقائي', sub: 'ملخص مكتوب بالأرقام المهمة في الملف من غير ما تعمل حاجة.' }
  };

  var st = { parsed: null, lookup: null, mode: 'filter', out: null, rows: null };

  function rowsOf(parsed, sel) {
    var s = parsed && parsed.sheets[+$(sel).value || 0];
    return s ? s.rows : [];
  }

  function fillCols(sel, rows, withNone) {
    var header = rows[0] || [];
    var width = XT.maxWidth(rows);
    sel.innerHTML = withNone ? '<option value="">— بدون —</option>' : '';
    for (var i = 0; i < width; i++) {
      var o = document.createElement('option');
      o.value = i;
      o.textContent = XT.toText(header[i]).replace(/\s+/g, ' ').trim() || ('عمود ' + (i + 1));
      sel.appendChild(o);
    }
  }

  function applyMode(mode) {
    st.mode = MODES[mode] ? mode : 'filter';
    $('ex-title').textContent = MODES[st.mode].title;
    $('ex-sub').textContent = MODES[st.mode].sub;
    ['filter', 'lookup', 'freq', 'dash', 'cond'].forEach(function (m) { $('ex-' + m).hidden = st.mode !== m; });
    $('ex-results').hidden = true;
    $('ex-summary').hidden = true;
    $('ex-chart').hidden = true;
    $('ex-print').hidden = st.mode === 'summary';
    $('ex-dl').hidden = st.mode === 'summary' || st.mode === 'dash';
  }

  function refreshCols() {
    var rows = rowsOf(st.parsed, 'ex-sheet');
    ['ex-f1col', 'ex-sortcol', 'ex-freqcol', 'ex-catcol', 'ex-valcol', 'ex-condcol', 'ex-key-main'].forEach(function (id) { fillCols($(id), rows); });
    $('ex-sortcol').innerHTML = '<option value="">— من غير ترتيب —</option>' + $('ex-sortcol').innerHTML;
    if (st.lookup) {
      var lr = rowsOf(st.lookup, 'ex-lookup-sheet');
      fillCols($('ex-key-lookup'), lr);
      fillCols($('ex-val-lookup'), lr);
    }
  }

  function showChart(el, kind, labels, values) {
    el.hidden = false;
    el.innerHTML = kind === 'pie' ? XC.pie(labels, values) : kind === 'line' ? XC.line(labels, values) : XC.bar(labels, values);
  }

  function init() {
    U.bindDrop('ex-drop', 'ex-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { U.showErr('ex-error', 'مش قادرين نقرا الملف ده.'); return; }
        st.parsed = ok[0];
        U.showErr('ex-error', '');
        $('ex-fname').textContent = ok[0].name;
        $('ex-fmeta').textContent = U.humanSize(ok[0].size) + ' · ' + ok[0].sheets.length + ' شيت';
        $('ex-drop').hidden = true;
        $('ex-filebox').style.display = 'flex';
        $('ex-sheet').innerHTML = ok[0].sheets.map(function (s, i) {
          return '<option value="' + i + '">' + U.esc(s.name) + ' (' + Math.max(0, s.rows.length - 1) + ' صف)</option>';
        }).join('');
        $('ex-options').hidden = false;
        refreshCols();
        applyMode(st.mode);
      });
    });

    U.bindDrop('ex-lookup-drop', 'ex-lookup-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { U.showErr('ex-error2', 'مش قادرين نقرا ملف البحث.'); return; }
        st.lookup = ok[0];
        $('ex-lookup-name').textContent = ok[0].name;
        $('ex-lookup-meta').textContent = U.humanSize(ok[0].size) + ' · ' + ok[0].sheets.length + ' شيت';
        $('ex-lookup-box').style.display = 'flex';
        $('ex-lookup-sheet').innerHTML = ok[0].sheets.map(function (s, i) {
          return '<option value="' + i + '">' + U.esc(s.name) + ' (' + Math.max(0, s.rows.length - 1) + ' صف)</option>';
        }).join('');
        refreshCols();
      });
    });

    $('ex-sheet').addEventListener('change', refreshCols);
    $('ex-lookup-sheet').addEventListener('change', refreshCols);
    $('ex-reset').addEventListener('click', function () {
      st.parsed = null;
      $('ex-drop').hidden = false; $('ex-filebox').style.display = 'none';
      $('ex-options').hidden = true; $('ex-results').hidden = true;
    });

    $('ex-run').addEventListener('click', function () {
      if (!st.parsed) return;
      var rows = rowsOf(st.parsed, 'ex-sheet');
      if (!rows.length) { U.showErr('ex-error2', 'الشيت فاضي.'); return; }
      U.showErr('ex-error2', '');
      var html = '', aoa = null, name = MODES[st.mode].title;

      if (st.mode === 'filter') {
        var filters = [{ col: +$('ex-f1col').value, op: $('ex-f1op').value, value: $('ex-f1val').value }];
        var sortCol = $('ex-sortcol').value;
        var res = XE.filterSort(rows, { filters: filters, sort: sortCol === '' ? null : { col: +sortCol, dir: $('ex-sortdir').value } });
        st.rows = res.rows; aoa = res.rows;
        U.stats('ex-stats', [
          { value: res.report.before, label: 'صف قبل' },
          { value: res.report.after, label: 'صف بعد', good: true },
          { value: res.report.before - res.report.after, label: 'صف اتشال' }
        ]);
        $('ex-resSub').textContent = 'اتصفّى ' + res.report.before + ' صف على ' + res.report.after + (sortCol === '' ? '' : ' — وات رتّب حسب ' + $('ex-sortcol').selectedOptions[0].textContent) + '.';
        html = U.previewTable(res.rows, 12, 8);
      } else if (st.mode === 'lookup') {
        if (!st.lookup) { U.showErr('ex-error2', 'محتاجين ملف جدول البحث.'); return; }
        var lrows = rowsOf(st.lookup, 'ex-lookup-sheet');
        var out = XE.lookupRows(rows, lrows, {
          mainKey: +$('ex-key-main').value, lookupKey: +$('ex-key-lookup').value,
          lookupValue: +$('ex-val-lookup').value
        });
        st.rows = out.rows; aoa = out.rows;
        U.stats('ex-stats', [
          { value: out.report.matched, label: 'صف اتلقى له قيمة', good: true },
          { value: out.report.missing, label: 'صف من غير قيمة' },
          { value: out.report.duplicateKeys, label: 'مفتاح مكرر في البحث' }
        ]);
        $('ex-resSub').textContent = 'اتضاف عمود «' + out.report.column + '» لـ ' + out.report.rows + ' صف.';
        html = U.previewTable(out.rows, 12, 8);
      } else if (st.mode === 'freq') {
        var fr = XE.freqTable(rows, +$('ex-freqcol').value);
        st.rows = [['القيمة', 'التكرار', 'النسبة %']].concat(fr.items.map(function (x) { return [x.value, x.count, Number(x.pct.toFixed(1))]; }));
        aoa = st.rows;
        U.stats('ex-stats', [
          { value: fr.distinct, label: 'قيم مختلفة' },
          { value: fr.total, label: 'صف', good: true },
          { value: fr.items[0] ? fr.items[0].value : '—', label: 'الأكتر تكرارًا' }
        ]);
        $('ex-resSub').textContent = 'عدّ التكرار في عمود «' + fr.column + '».';
        html = U.tableFromAoA(st.rows.slice(0, 21));
        showChart($('ex-chart'), 'bar', fr.items.slice(0, 12).map(function (x) { return x.value; }), fr.items.slice(0, 12).map(function (x) { return x.count; }));
      } else if (st.mode === 'dash') {
        var d = XE.dashboard(rows, { catIndex: +$('ex-catcol').value, valueIndex: +$('ex-valcol').value });
        st.rows = null;
        U.stats('ex-stats', [
          { value: d.rows, label: 'صف' },
          { value: XC.fmt(d.sum), label: 'مجموع ' + d.valueName },
          { value: XC.fmt(d.mean), label: 'متوسط' },
          { value: XC.fmt(d.max), label: 'أكبر قيمة' }
        ]);
        $('ex-resSub').textContent = d.groupsCount + ' مجموعة حسب «' + d.catName + '» — القيمة: ' + d.valueName + '.';
        var topRows = [['التصنيف', 'المجموع', 'عدد الصفوف']].concat(d.top.map(function (g) { return [g.key, g.sum, g.rows]; }));
        html = U.tableFromAoA(topRows);
        showChart($('ex-chart'), 'bar', d.groups.slice(0, 12).map(function (g) { return g.key; }), d.groups.slice(0, 12).map(function (g) { return g.sum || 0; }));
      } else if (st.mode === 'cond') {
        var cr = XE.condRows(rows, { col: +$('ex-condcol').value, op: $('ex-condop').value, value: $('ex-condval').value });
        st.rows = cr.rows; aoa = cr.rows; st.flags = cr.flags; st.color = $('ex-condcolor').value;
        U.stats('ex-stats', [
          { value: cr.report.hits, label: 'صف مطابق', good: true },
          { value: cr.report.total - cr.report.hits, label: 'صف مش مطابق' }
        ]);
        $('ex-resSub').textContent = 'اتضاف عمود «' + cr.report.column + '» — ' + cr.report.hits + ' صف عليه ✔.';
        html = condPreview(cr.rows, cr.flags, st.color);
      } else {
        var sm = XE.summary(rows, {});
        $('ex-summary').hidden = false;
        $('ex-summary').innerHTML = sm.lines.map(function (l) { return '<p>' + U.esc(l) + '</p>'; }).join('');
        U.stats('ex-stats', [
          { value: rows.length - 1, label: 'صف' },
          { value: XT.maxWidth(rows), label: 'عمود' },
          { value: sm.stats.filter(function (s) { return s.numeric > 0; }).length, label: 'عمود رقمي' }
        ]);
        $('ex-resSub').textContent = 'ملخص الملف — جاهز للنسخ.';
        html = '';
      }

      $('ex-table').innerHTML = html;
      st.aoa = aoa;
      $('ex-results').hidden = false;
    });

    $('ex-dl').addEventListener('click', function () {
      if (!st.aoa) return;
      var wb = XT.wbFromSheets([{ name: 'النتيجة', rows: st.aoa }]);
      U.download(MODES[st.mode].title + '.xlsx', new Uint8Array(XT.writeWorkbook(wb)),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });

    $('ex-print').addEventListener('click', function () {
      var rows = st.mode === 'cond' ? st.rows : st.aoa;
      if (!rows) return;
      var html = '<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><title>' + U.esc(MODES[st.mode].title) +
        '</title><style>@page{size:A4 landscape;margin:10mm}body{font-family:"Segoe UI",Tahoma,sans-serif}' +
        'table{width:100%;border-collapse:collapse;font-size:10pt}th,td{border:1px solid #b9c9c3;padding:3px 5px;text-align:right}' +
        'th{background:#e7f4f0}tr.hit td{background:#fff3cd}</style></head><body><h1 style="font-size:14pt">' + U.esc(MODES[st.mode].title) + '</h1><table>';
      rows.forEach(function (r, i) {
        var cls = (st.mode === 'cond' && i > 0 && st.flags && st.flags[i - 1]) ? ' class="hit"' : '';
        html += '<tr' + cls + '>' + r.map(function (c) { return (i === 0 ? '<th>' : '<td>') + U.esc(XT.toText(c)) + (i === 0 ? '</th>' : '</td>'); }).join('') + '</tr>';
      });
      html += '</table></body></html>';
      var frame = document.createElement('iframe');
      frame.style.cssText = 'position:fixed;left:-9999px;top:0;width:0;height:0;border:0';
      document.body.appendChild(frame);
      var doc = frame.contentWindow.document;
      doc.open(); doc.write(html); doc.close();
      setTimeout(function () { try { frame.contentWindow.focus(); frame.contentWindow.print(); } catch (e) {} }, 350);
    });
  }

  function condPreview(rows, flags, color) {
    var cls = color === 'bad' ? 'rowbad' : color === 'good' ? 'rowgood' : color === 'info' ? 'rowinfo' : 'rowwarn';
    var html = '<div class="tblwrap"><table><tbody>';
    rows.forEach(function (r, i) {
      var c = i === 0 ? '' : (flags[i - 1] ? ' class="' + cls + '"' : '');
      html += '<tr' + c + '>' + r.map(function (v) { return (i === 0 ? '<th>' : '<td>') + U.esc(XT.toText(v)) + (i === 0 ? '</th>' : '</td>'); }).join('') + '</tr>';
    });
    return html + '</tbody></table></div>';
  }

  window.XTUI_INIT4 = function () { init(); };
  window.XTEX_MODE = applyMode;
})();
/* أدوات إكسل — واجهة النصوص العربية. */
(function () {
  'use strict';
  var U = window.__UI, XT = window.XT, XTX = window.XTX;
  var $ = U.$;

  var MODES = {
    textclean: { title: 'تنظيف النص العربي', sub: 'مسافات مخفية، حروف اتجاه، تطويل، وأرقام عربية — كلها تتظبط في خطوة.' },
    hamza: { title: 'توحيد الهمزات والتاء المربوطة', sub: 'أ/إ/آ → ا، وى → ي، وة → ه لو حبيت — عشان الأسماء اللي مكتوبة بأشكال مختلفة تتقابل.' },
    mojibake: { title: 'تصحيح الترميز المشوّه', sub: 'نص طالع رموز غريبة (Ø£ØÙ…Ø¯) بيرجع عربي سليم.' },
    names: { title: 'فصل الاسم الأول والأخير', sub: 'عمود اسم كامل → أول ووسط وأخير.' },
    tashkeel: { title: 'إزالة التشكيل', sub: 'شيل الفتحات والضمات والشدّات من النص.' }
  };

  var st = { parsed: null, mode: 'textclean', out: null };

  function rowsOf() {
    var s = st.parsed && st.parsed.sheets[+$('tx-sheet').value || 0];
    return s ? s.rows : [];
  }

  function fillCols() {
    var rows = rowsOf();
    var header = rows[0] || [];
    var width = XT.maxWidth(rows);
    ['tx-col', 'tx-namecol'].forEach(function (id) {
      var sel = $(id);
      sel.innerHTML = '';
      for (var i = 0; i < width; i++) {
        var o = document.createElement('option');
        o.value = i;
        o.textContent = XT.toText(header[i]).replace(/\s+/g, ' ').trim() || ('عمود ' + (i + 1));
        sel.appendChild(o);
      }
    });
  }

  function applyMode(mode) {
    st.mode = MODES[mode] ? mode : 'textclean';
    $('tx-title').textContent = MODES[st.mode].title;
    $('tx-sub').textContent = MODES[st.mode].sub;
    $('tx-clean-opts').hidden = st.mode !== 'textclean';
    $('tx-hamza-opts').hidden = st.mode !== 'hamza';
    $('tx-moj-opts').hidden = st.mode !== 'mojibake';
    $('tx-names-opts').hidden = st.mode !== 'names';
    $('tx-tash-opts').hidden = st.mode !== 'tashkeel';
    $('tx-scope-block').hidden = st.mode === 'names' || st.mode === 'mojibake';
    $('tx-results').hidden = true;
  }

  function scopeCols() {
    if ($('tx-scope').value === 'all') return null;
    return [+$('tx-col').value || 0];
  }

  function init() {
    U.bindDrop('tx-drop', 'tx-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { U.showErr('tx-error', 'مش قادرين نقرا الملف ده.'); return; }
        st.parsed = ok[0];
        U.showErr('tx-error', '');
        $('tx-fname').textContent = ok[0].name;
        $('tx-fmeta').textContent = U.humanSize(ok[0].size) + ' · ' + ok[0].sheets.length + ' شيت';
        $('tx-drop').hidden = true;
        $('tx-filebox').style.display = 'flex';
        $('tx-sheet').innerHTML = ok[0].sheets.map(function (s, i) {
          return '<option value="' + i + '">' + U.esc(s.name) + ' (' + Math.max(0, s.rows.length - 1) + ' صف)</option>';
        }).join('');
        $('tx-options').hidden = false;
        fillCols();
        applyMode(st.mode);
      });
    });
    $('tx-sheet').addEventListener('change', fillCols);
    $('tx-scope').addEventListener('change', function () { $('tx-colField').hidden = $('tx-scope').value !== 'one'; });
    $('tx-reset').addEventListener('click', function () {
      st.parsed = null;
      $('tx-drop').hidden = false; $('tx-filebox').style.display = 'none';
      $('tx-options').hidden = true; $('tx-results').hidden = true;
    });

    $('tx-run').addEventListener('click', function () {
      var rows = rowsOf();
      if (!rows.length) return;
      var res, note = '';
      if (st.mode === 'textclean') {
        res = XTX.cleanText(rows, {
          cols: scopeCols(), spaces: $('tx-spaces').checked, invisible: $('tx-invisible').checked,
          tatweel: $('tx-tatweel').checked, digits: $('tx-digits').checked
        });
        U.stats('tx-stats', [{ value: res.report.changed, label: 'خلية اتظبطت', good: true }, { value: res.report.cells, label: 'خلية اتفحصت' }]);
        note = 'اتظبط ' + res.report.changed + ' خلية.';
      } else if (st.mode === 'hamza') {
        res = XTX.unifyLetters(rows, { cols: scopeCols(), alef: $('tx-alef').checked, ya: $('tx-ya').checked, ta: $('tx-ta').checked });
        U.stats('tx-stats', [{ value: res.report.changed, label: 'خلية اتغيّرت', good: true }, { value: res.report.cells, label: 'خلية اتفحصت' }]);
        note = 'اتوحّد ' + res.report.changed + ' خلية.';
      } else if (st.mode === 'mojibake') {
        res = XTX.fixMojibake(rows, {});
        U.stats('tx-stats', [{ value: res.report.fixed, label: 'خلية اتصححت', good: true }, { value: res.report.candidates, label: 'خلية كانت مشوّهة' }]);
        note = res.report.fixed ? 'اتصلح ' + res.report.fixed + ' خلية.' : 'مفيش نص مشوّه في الملف.';
      } else if (st.mode === 'names') {
        res = XTX.splitNames(rows, { colIndex: +$('tx-namecol').value || 0, keepOriginal: $('tx-keepname').checked });
        U.stats('tx-stats', [{ value: 3, label: 'أعمدة جديدة', good: true }, { value: res.report.rows, label: 'صف' }]);
        note = 'اتقسم «' + res.report.column + '» لأول ووسط وأخير.';
      } else {
        res = XTX.removeTashkeel(rows, { cols: scopeCols(), tatweel: $('tx-withTatweel').checked });
        U.stats('tx-stats', [{ value: res.report.changed, label: 'خلية اتشال منها التشكيل', good: true }]);
        note = 'اتشال التشكيل من ' + res.report.changed + ' خلية.';
      }
      st.out = res.rows;
      $('tx-resSub').textContent = note;
      $('tx-preview').innerHTML = U.previewTable(res.rows, 10, 8);
      $('tx-results').hidden = false;
    });

    $('tx-dl').addEventListener('click', function () {
      if (!st.out) return;
      var name = st.parsed.sheets[+$('tx-sheet').value || 0].name;
      var wb = XT.wbFromSheets([{ name: name, rows: st.out }]);
      U.download('ناتج - ' + MODES[st.mode].title + '.xlsx', new Uint8Array(XT.writeWorkbook(wb)),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });
  }

  window.XTUI_INIT5 = function () { init(); };
  window.XTTX_MODE = applyMode;
})();
/* أدوات إكسل — واجهة صفوف وأعمدة: قلب الجدول، فك الأعمدة، تعبئة/دمج الخلايا، تقسيم خلية لصفوف. */
(function () {
  'use strict';
  var U = window.__UI, XT = window.XT, XTRW = window.XTRW;
  var $ = U.$;

  var MODES = {
    transpose: { title: 'تحويل الصفوف لأعمدة', sub: 'جدول مقلوب: كل صف يبقى عمود، وكل عمود يبقى صف — بنفس البيانات.' },
    unpivot: { title: 'فك الجداول المتداخلة', sub: 'جدول فيه عمود لكل شهر أو فرع → عمودين: البُعد والقيمة، جاهز للجداول المحورية.' },
    fillcells: { title: 'دمج خلايا', sub: 'خلايا فاضية تحت بعض تتعبّى بالقيمة اللي فوقها، أو نصوص أكتر من عمود تتدمج في عمود واحد.' },
    splitrows: { title: 'تقسيم خلية لأكتر من صف', sub: 'خلية فيها أكتر من قيمة مفصولة بفاصلة → صف لكل قيمة، وباقي الأعمدة تتكرر.' }
  };

  var st = { parsed: null, mode: 'transpose', out: null };

  function rowsOf() {
    var s = st.parsed && st.parsed.sheets[+$('rw-sheet').value || 0];
    return s ? s.rows : [];
  }

  function nameOf(i) {
    var header = rowsOf()[0] || [];
    return XT.toText(header[i]).replace(/\s+/g, ' ').trim() || ('عمود ' + (i + 1));
  }

  function fillCols() {
    var rows = rowsOf();
    var width = XT.maxWidth(rows);

    var sel = $('rw-col');
    sel.innerHTML = '';
    var list = $('rw-cols');
    var idList = $('rw-idcols');
    list.innerHTML = '';
    idList.innerHTML = '';

    for (var i = 0; i < width; i++) {
      var o = document.createElement('option');
      o.value = i;
      o.textContent = nameOf(i);
      sel.appendChild(o);

      var lab = document.createElement('label');
      lab.className = 'chk';
      lab.innerHTML = '<input type="checkbox" value="' + i + '"' + (i === 0 ? ' checked' : '') + '><span>' + U.esc(nameOf(i)) + '</span>';
      list.appendChild(lab);

      var lab2 = document.createElement('label');
      lab2.className = 'chk';
      lab2.innerHTML = '<input type="checkbox" value="' + i + '"' + (i === 0 ? ' checked' : '') + '><span>' + U.esc(nameOf(i)) + '</span>';
      idList.appendChild(lab2);
    }
  }

  function checked(boxId) {
    return Array.prototype.slice.call($(boxId).querySelectorAll('input[type=checkbox]'))
      .filter(function (c) { return c.checked; })
      .map(function (c) { return +c.value; });
  }

  function applyMode(mode) {
    st.mode = MODES[mode] ? mode : 'transpose';
    $('rw-title').textContent = MODES[st.mode].title;
    $('rw-sub').textContent = MODES[st.mode].sub;
    $('rw-transpose-opts').hidden = st.mode !== 'transpose';
    $('rw-unpivot-opts').hidden = st.mode !== 'unpivot';
    $('rw-fill-opts').hidden = st.mode !== 'fillcells';
    $('rw-split-opts').hidden = st.mode !== 'splitrows';
    $('rw-results').hidden = true;
  }

  function init() {
    U.bindDrop('rw-drop', 'rw-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { U.showErr('rw-error', 'مش قادرين نقرا الملف ده.'); return; }
        st.parsed = ok[0];
        U.showErr('rw-error', '');
        $('rw-fname').textContent = ok[0].name;
        $('rw-fmeta').textContent = U.humanSize(ok[0].size) + ' · ' + ok[0].sheets.length + ' شيت';
        $('rw-drop').hidden = true;
        $('rw-filebox').style.display = 'flex';
        $('rw-sheet').innerHTML = ok[0].sheets.map(function (s, i) {
          return '<option value="' + i + '">' + U.esc(s.name) + ' (' + Math.max(0, s.rows.length - 1) + ' صف)</option>';
        }).join('');
        $('rw-options').hidden = false;
        fillCols();
        applyMode(st.mode);
      });
    });
    $('rw-sheet').addEventListener('change', fillCols);
    $('rw-reset').addEventListener('click', function () {
      st.parsed = null;
      $('rw-drop').hidden = false; $('rw-filebox').style.display = 'none';
      $('rw-options').hidden = true; $('rw-results').hidden = true;
    });

    $('rw-run').addEventListener('click', function () {
      var rows = rowsOf();
      if (!rows.length) return;
      var res, note = '';
      U.showErr('rw-error2', '');

      if (st.mode === 'transpose') {
        res = XTRW.transpose(rows, {});
        U.stats('rw-stats', [
          { value: res.report.toRows, label: 'صف في الناتج', good: true },
          { value: res.report.toCols, label: 'عمود في الناتج' },
          { value: res.report.fromRows, label: 'صف الأصلي' }
        ]);
        note = 'الجدول اتقلب: ' + res.report.fromRows + ' صف × ' + res.report.fromCols + ' عمود بقى ' + res.report.toRows + ' × ' + res.report.toCols + '.';
      } else if (st.mode === 'unpivot') {
        var ids = checked('rw-idcols');
        if (!ids.length) { U.showErr('rw-error2', 'اختار عمود واحد على الأقل يفضل زي ما هو.'); return; }
        res = XTRW.unpivot(rows, {
          idCols: ids,
          dimName: $('rw-dimname').value.trim() || 'البُعد',
          valName: $('rw-valname').value.trim() || 'القيمة',
          dropBlanks: $('rw-dropblank').checked
        });
        if (!res.report.valueCols) { U.showErr('rw-error2', 'لازم يكون فيه عمود قيمة واحد على الأقل غير أعمدة المفتاح.'); return; }
        U.stats('rw-stats', [
          { value: res.report.outputRows, label: 'صف في الناتج', good: true },
          { value: res.report.valueCols, label: 'عمود اتفك' },
          { value: res.report.skipped, label: 'خلية فاضية اتخطّت' }
        ]);
        note = 'اتفك ' + res.report.valueCols + ' عمود في ' + res.report.outputRows + ' صف.';
      } else if (st.mode === 'fillcells') {
        var cols = checked('rw-cols');
        if (!cols.length) { U.showErr('rw-error2', 'اختار عمود واحد على الأقل.'); return; }
        if ($('rw-mode-concat').checked) {
          res = XTRW.joinCells(rows, {
            cols: cols, sep: $('rw-sep').value, skipBlanks: $('rw-skipblank').checked,
            newName: $('rw-newname').value.trim() || 'مدمج'
          });
          U.stats('rw-stats', [
            { value: res.report.joined, label: 'صف اتعمل له دمج', good: true },
            { value: res.report.cols, label: 'عمود اتدمج' }
          ]);
          note = 'اتدمجت ' + res.report.cols + ' أعمدة في عمود «' + res.report.newName + '».';
        } else {
          res = XTRW.fillDown(rows, { cols: cols });
          U.stats('rw-stats', [
            { value: res.report.filled, label: 'خلية اتعبّت', good: true },
            { value: res.report.groups, label: 'مجموعة' }
          ]);
          note = res.report.filled ? 'اتعبّت ' + res.report.filled + ' خلية فاضية من القيمة اللي فوقها.' : 'مفيش خلايا فاضية تحت قيم — مفيش حاجة تتعبّى.';
        }
      } else {
        res = XTRW.splitCellToRows(rows, {
          col: +$('rw-col').value || 0,
          seps: $('rw-seps').value || ',،;؛/|',
          trim: $('rw-trim').checked,
          keepEmpty: $('rw-keepempty').checked
        });
        U.stats('rw-stats', [
          { value: res.report.outputRows, label: 'صف في الناتج', good: true },
          { value: res.report.splitRows, label: 'صف اتقسم' },
          { value: res.report.inputRows, label: 'صف الأصلي' }
        ]);
        note = '«' + res.report.column + '» اتقسم: ' + res.report.inputRows + ' صف بقوا ' + res.report.outputRows + ' صف.';
      }

      st.out = res.rows;
      $('rw-resSub').textContent = note;
      $('rw-preview').innerHTML = U.previewTable(res.rows, 10, 8);
      $('rw-results').hidden = false;
    });

    $('rw-dl').addEventListener('click', function () {
      if (!st.out) return;
      var name = st.parsed.sheets[+$('rw-sheet').value || 0].name;
      var wb = XT.wbFromSheets([{ name: XT.safeSheetName(name), rows: st.out }]);
      U.download('ناتج - ' + MODES[st.mode].title + '.xlsx', new Uint8Array(XT.writeWorkbook(wb)),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });
  }

  window.XTUI_INIT6 = function () { init(); };
  window.XTRW_MODE = applyMode;
})();
/* أدوات إكسل — واجهة صيغ ومعادلات: مولّد معادلات، تحويل المعادلات لقيم، شرح معادلة. */
(function () {
  'use strict';
  var U = window.__UI, XT = window.XT, XTFM = window.XTFM;
  var $ = U.$;

  var MODES = {
    fgen: { title: 'مولّد معادلات جاهزة', sub: 'اختار النوع والأعمدة، وتطلع لك معادلة صح تنسخها في الإكسل — ومعاها شرح بالعربي.' },
    fvalues: { title: 'تحويل المعادلات لقيم', sub: 'نسخة من الملف بالنتايج بس، من غير معادلات — عشان تبعتها لحد أو ترفعها مكان ما المعادلات تتكسر.' },
    fexplain: { title: 'شرح معادلة بالعربي', sub: 'تلزق أي معادلة، وتطلع لك كل جزء معناها إيه، ولو فيها غلطة شائعة تقولك.' }
  };

  var FIELD_LABELS = {
    valueCol: ['العمود اللي فيه القيمة اللي بتدور عليها', 'col'],
    criteriaCol: ['عمود الشرط', 'col'],
    sumCol: ['عمود الأرقام اللي هتتجمع', 'col'],
    testCol: ['العمود اللي هتختبره', 'col'],
    keyCol: ['عمود البحث (فيه القيمة)', 'col'],
    returnCol: ['العمود اللي عايز تجيبه', 'col'],
    lastRow: ['آخر صف في البيانات', 'num'],
    criteria: ['قيمة الشرط', 'text'],
    value: ['الرقم اللي تقارن بيه', 'text'],
    op: ['المقارنة', 'op'],
    thenText: ['لو الشرط صح اكتب', 'text'],
    elseText: ['لو الشرط غلط اكتب', 'text']
  };

  var st = { parsed: null, mode: 'fgen', out: null, formula: null };

  function rowsOf() {
    var s = st.parsed && st.parsed.sheets[+$('fm-sheet').value || 0];
    return s ? s.rows : [];
  }

  function sheetName() {
    var s = st.parsed && st.parsed.sheets[+$('fm-sheet').value || 0];
    return s ? s.name : 'الشيت';
  }

  function colOptions() {
    var rows = rowsOf();
    var width = XT.maxWidth(rows);
    var header = rows[0] || [];
    var html = '';
    for (var i = 0; i < width; i++) {
      var nm = XT.toText(header[i]).replace(/\s+/g, ' ').trim() || ('عمود ' + (i + 1));
      html += '<option value="' + i + '">' + U.esc(XTFM.colLetter(i) + ' — ' + nm) + '</option>';
    }
    return html;
  }

  function buildFields() {
    var kind = $('fm-kind').value;
    var spec = XTFM.KINDS[kind];
    var box = $('fm-fields');
    box.innerHTML = '';
    if (!spec) return;
    spec.fields.forEach(function (f) {
      var meta = FIELD_LABELS[f] || [f, 'text'];
      var wrap = document.createElement('div');
      wrap.className = 'field';
      var id = 'fm-f-' + f;
      var control = '';
      if (meta[1] === 'col') control = '<select id="' + id + '">' + colOptions() + '</select>';
      else if (meta[1] === 'num') control = '<input type="number" id="' + id + '" value="' + Math.max(2, rowsOf().length) + '" min="2">';
      else if (meta[1] === 'op') control = '<select id="' + id + '"><option>&gt;=</option><option>&gt;</option><option>&lt;=</option><option>&lt;</option><option>=</option><option>&lt;&gt;</option></select>';
      else control = '<input type="text" id="' + id + '">';
      wrap.innerHTML = '<label for="' + id + '">' + U.esc(meta[0]) + '</label>' + control;
      box.appendChild(wrap);
    });
  }

  function fieldVal(f) {
    var el = $('fm-f-' + f);
    if (!el) return '';
    return el.value;
  }

  function applyMode(mode) {
    st.mode = MODES[mode] ? mode : 'fgen';
    $('fm-title').textContent = MODES[st.mode].title;
    $('fm-sub').textContent = MODES[st.mode].sub;
    $('fm-fileblock').hidden = st.mode === 'fexplain';
    $('fm-fgen-block').hidden = st.mode !== 'fgen';
    $('fm-fvalues-block').hidden = st.mode !== 'fvalues';
    $('fm-explain-block').hidden = st.mode !== 'fexplain';
    $('fm-fgen-res').hidden = st.mode !== 'fgen';
    $('fm-fvalues-res').hidden = st.mode !== 'fvalues';
    $('fm-explain-res').hidden = st.mode !== 'fexplain';
    $('fm-results').hidden = true;
  }

  function init() {
    U.bindDrop('fm-drop', 'fm-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { U.showErr('fm-error', 'مش قادرين نقرا الملف ده.'); return; }
        st.parsed = ok[0];
        U.showErr('fm-error', '');
        $('fm-fname').textContent = ok[0].name;
        $('fm-fmeta').textContent = U.humanSize(ok[0].size) + ' · ' + ok[0].sheets.length + ' شيت';
        $('fm-drop').hidden = true;
        $('fm-filebox').style.display = 'flex';
        $('fm-sheet').innerHTML = ok[0].sheets.map(function (s, i) {
          return '<option value="' + i + '">' + U.esc(s.name) + ' (' + Math.max(0, s.rows.length - 1) + ' صف)</option>';
        }).join('');
        $('fm-options').hidden = false;
        buildFields();
        applyMode(st.mode);
      });
    });
    $('fm-sheet').addEventListener('change', buildFields);
    $('fm-kind').addEventListener('change', buildFields);
    $('fm-reset').addEventListener('click', function () {
      st.parsed = null;
      $('fm-drop').hidden = false; $('fm-filebox').style.display = 'none';
      $('fm-options').hidden = true; $('fm-results').hidden = true;
    });

    /* مولّد المعادلات */
    $('fm-gen').addEventListener('click', function () {
      if (!st.parsed) { U.showErr('fm-error', 'اختار ملف الأول عشان نعرف الأعمدة.'); return; }
      var kind = $('fm-kind').value;
      var spec = XTFM.KINDS[kind];
      var o = { row: 2, sheet: sheetName() };
      (spec.fields || []).forEach(function (f) { o[f] = fieldVal(f); });
      var res = XTFM.buildFormula(kind, o);
      if (!res) { U.showErr('fm-error2', 'مش عارفين نبني النوع ده.'); return; }
      U.showErr('fm-error2', '');
      st.formula = { kind: kind, opts: o, spec: spec };
      $('fm-formula').textContent = res.formula;
      $('fm-what').textContent = res.what + ' ' + (res.note || '');
      $('fm-results').hidden = false;
      U.stats('fm-stats', [{ value: XTFM.colLetter(o.valueCol || o.criteriaCol || o.testCol || 0), label: 'العمود الأساسي', good: true }]);
    });

    $('fm-copy').addEventListener('click', function () {
      var txt = $('fm-formula').textContent;
      var done = function () { $('fm-copy').textContent = 'اتنسخت ✔'; setTimeout(function () { $('fm-copy').textContent = 'انسخ المعادلة'; }, 1800); };
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(txt).then(done, function () { U.showErr('fm-error2', 'النسخ مش متاح في المتصفح ده — علّم النص وانسخه بإيدك.'); });
      } else {
        U.showErr('fm-error2', 'النسخ التلقائي مش متاح — علّم النص وانسخه بإيدك.');
      }
    });

    $('fm-dl').addEventListener('click', function () {
      if (!st.formula) return;
      var rows = rowsOf();
      var width = XT.maxWidth(rows);
      var out = rows.map(function (r) {
        var row = (r || []).slice();
        while (row.length < width) row.push(null);
        return row;
      });
      var head = out[0] || [];
      head.push('معادلة ' + st.formula.kind.toUpperCase());
      out[0] = head;
      for (var i = 1; i < out.length; i++) {
        var o = {};
        for (var k in st.formula.opts) o[k] = st.formula.opts[k];
        o.row = i + 1;
        var built = XTFM.buildFormula(st.formula.kind, o);
        out[i].push(built ? built.formula : '');
      }
      var wb = XT.wbFromSheets([{ name: XT.safeSheetName(sheetName()), rows: out }]);
      U.download('ناتج - ' + MODES[st.mode].title + '.xlsx', new Uint8Array(XT.writeWorkbook(wb)),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });

    /* تحويل المعادلات لقيم */
    $('fm-toValues').addEventListener('click', function () {
      if (!st.parsed) return;
      var res = XTFM.formulasToValues(st.parsed);
      st.out = res.sheets;
      var rep = res.report;
      U.stats('fm-vstats', [
        { value: rep.total, label: 'معادلة في الملف', good: true },
        { value: rep.missing, label: 'من غير قيمة محفوظة' }
      ]);
      var note = rep.total
        ? 'الناتج فيه القيم بس (' + rep.total + ' معادلة اتحوّلت).'
        : 'الملف مفيهوش معادلات أصلاً — القيم اللي فيه زي ما هي.';
      if (rep.missing) note += ' في ' + rep.missing + ' معادلة من غير قيمة محفوظة في الملف، يعني الإكسل ما حسبهاش وقت الحفظ — افتح الملف في Excel، اضغط حفظ، وارجع ارفعه تاني.';
      $('fm-vsub').textContent = note;
      $('fm-vpreview').innerHTML = U.previewTable(res.sheets[0] ? res.sheets[0].rows : [], 8, 6);
      $('fm-results').hidden = false;
    });

    $('fm-vdl').addEventListener('click', function () {
      if (!st.out) return;
      var wb = XT.wbFromSheets(st.out.map(function (s) { return { name: XT.safeSheetName(s.name), rows: s.rows }; }));
      U.download('ناتج - قيم بس.xlsx', new Uint8Array(XT.writeWorkbook(wb)),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });

    /* شرح معادلة */
    $('fm-explain').addEventListener('click', function () {
      var res = XTFM.explainFormula($('fm-formulaInput').value);
      if (res.error) { U.showErr('fm-error3', res.error); return; }
      U.showErr('fm-error3', '');
      $('fm-summary').textContent = res.summary;
      var rows = [['الجزء', 'معناه']];
      res.parts.forEach(function (p) { rows.push([p.token, p.label]); });
      $('fm-parts').innerHTML = U.tableFromAoA(rows);
      $('fm-warns').innerHTML = (res.warnings || []).length
        ? '<ul style="margin:8px 0 0;padding-inline-start:20px">' + res.warnings.map(function (w) { return '<li>' + U.esc(w) + '</li>'; }).join('') + '</ul>'
        : '<p class="sub" style="margin:6px 0 0">مفيش أخطاء شائعة ظاهرة في المعادلة.</p>';
      $('fm-results').hidden = false;
    });
  }

  window.XTUI_INIT7 = function () { init(); };
  window.XTFM_MODE = applyMode;
})();
/* أدوات إكسل — واجهة أرقام: تقريب وتنسيق، حاسبة نسبة، تحويل وحدات. */
(function () {
  'use strict';
  var U = window.__UI, XT = window.XT, XTN = window.XTN, XLSX = window.XLSX;
  var $ = U.$;

  var MODES = {
    numbers: { title: 'تقريب وتنسيق', sub: 'تقريب لعدد منازل، فاصلة آلاف، ونسبة مئوية — الأرقام تفضل أرقام في الإكسل، مش نص.' },
    percent: { title: 'حاسبة نسبة وتغيّر', sub: 'نسبة من الإجمالي، نسبة التغيّر بين رقمين، وزيادة أو خصم بنسبة — بحسابها خطوة خطوة.' },
    units: { title: 'تحويل وحدات', sub: 'طول، وزن، مساحة، حجم، سرعة، بيانات، وقت، حرارة، وعملة بمعدل تحدده أنت.' }
  };

  var st = { parsed: null, mode: 'numbers', out: null, formats: null };

  function rowsOf() {
    var s = st.parsed && st.parsed.sheets[+$('nv-sheet').value || 0];
    return s ? s.rows : [];
  }

  function fillCols() {
    var rows = rowsOf();
    var width = XT.maxWidth(rows);
    var header = rows[0] || [];
    var box = $('nv-cols');
    box.innerHTML = '';
    for (var i = 0; i < width; i++) {
      var nm = XT.toText(header[i]).replace(/\s+/g, ' ').trim() || ('عمود ' + (i + 1));
      var lab = document.createElement('label');
      lab.className = 'chk';
      lab.innerHTML = '<input type="checkbox" value="' + i + '"><span>' + U.esc(nm) + '</span>';
      box.appendChild(lab);
    }
  }

  function checked() {
    return Array.prototype.slice.call($('nv-cols').querySelectorAll('input[type=checkbox]'))
      .filter(function (c) { return c.checked; })
      .map(function (c) { return +c.value; });
  }

  function applyMode(mode) {
    st.mode = MODES[mode] ? mode : 'numbers';
    $('nv-title').textContent = MODES[st.mode].title;
    $('nv-sub').textContent = MODES[st.mode].sub;
    $('nv-fileblock').hidden = st.mode !== 'numbers';
    $('nv-options').hidden = st.mode !== 'numbers' || !st.parsed;
    $('nv-percent').hidden = st.mode !== 'percent';
    $('nv-units').hidden = st.mode !== 'units';
    $('nv-results').hidden = true;
  }

  /* ---------- وحدات ---------- */

  function fillUnits() {
    var cat = $('nv-cat').value;
    var group = XTN.UNITS[cat];
    var from = $('nv-from'), to = $('nv-to');
    from.innerHTML = ''; to.innerHTML = '';
    if (cat === 'currency') {
      [['جنيه مصري', 'EGP'], ['دولار', 'USD'], ['يورو', 'EUR'], ['ريال سعودي', 'SAR'], ['درهم', 'AED'], ['جنيه إسترليني', 'GBP']].forEach(function (c, i) {
        var a = document.createElement('option'); a.value = c[0]; a.textContent = c[0] + ' (' + c[1] + ')'; from.appendChild(a);
        var b = document.createElement('option'); b.value = c[0]; b.textContent = c[0] + ' (' + c[1] + ')'; to.appendChild(b);
      });
      to.value = 'دولار';
      $('nv-rateField').hidden = false;
      updateRateLabel();
      return;
    }
    $('nv-rateField').hidden = true;
    var names = Object.keys(group.units);
    names.forEach(function (n, i) {
      var a = document.createElement('option'); a.value = n; a.textContent = n; from.appendChild(a);
      var b = document.createElement('option'); b.value = n; b.textContent = n; to.appendChild(b);
    });
    to.selectedIndex = names.length > 1 ? 1 : 0;
  }

  function init() {
    U.bindDrop('nv-drop', 'nv-file', function (files) {
      U.readFiles(files.slice(0, 1), null, function (ok) {
        if (!ok.length) { U.showErr('nv-error', 'مش قادرين نقرا الملف ده.'); return; }
        st.parsed = ok[0];
        U.showErr('nv-error', '');
        $('nv-fname').textContent = ok[0].name;
        $('nv-fmeta').textContent = U.humanSize(ok[0].size) + ' · ' + ok[0].sheets.length + ' شيت';
        $('nv-drop').hidden = true;
        $('nv-filebox').style.display = 'flex';
        $('nv-sheet').innerHTML = ok[0].sheets.map(function (s, i) {
          return '<option value="' + i + '">' + U.esc(s.name) + ' (' + Math.max(0, s.rows.length - 1) + ' صف)</option>';
        }).join('');
        $('nv-options').hidden = false;
        fillCols();
        applyMode(st.mode);
      });
    });
    $('nv-sheet').addEventListener('change', fillCols);
    $('nv-reset').addEventListener('click', function () {
      st.parsed = null;
      $('nv-drop').hidden = false; $('nv-filebox').style.display = 'none';
      $('nv-options').hidden = true; $('nv-results').hidden = true;
    });

    $('nv-run').addEventListener('click', function () {
      var rows = rowsOf();
      if (!rows.length) return;
      var cols = checked();
      if (!cols.length) { U.showErr('nv-error2', 'اختار عمود واحد على الأقل فيه أرقام.'); return; }
      U.showErr('nv-error2', '');
      var res = XTN.formatNumbers(rows, {
        cols: cols,
        decimals: +$('nv-dec').value || 0,
        mode: $('nv-round').value,
        thousands: $('nv-thousands').checked,
        percentFormat: $('nv-percentfmt').checked,
        scale: $('nv-scale').value
      });
      st.out = res.rows;
      st.formats = res.formats;
      U.stats('nv-stats', [
        { value: res.report.cells, label: 'خلية رقمية اتنسّقت', good: true },
        { value: res.report.changed, label: 'قيمة اتغيّرت' },
        { value: res.report.skipped, label: 'خلية مش رقم' }
      ]);
      $('nv-resSub').textContent = 'اتنسّق ' + res.report.cols + ' عمود. الشكل في الإكسل: ' + XTN.numberFormat({
        decimals: +$('nv-dec').value || 0, thousands: $('nv-thousands').checked, percentFormat: $('nv-percentfmt').checked
      }) + '.';
      $('nv-preview').innerHTML = U.previewTable(res.rows, 10, 8);
      $('nv-results').hidden = false;
    });

    $('nv-dl').addEventListener('click', function () {
      if (!st.out) return;
      var name = st.parsed.sheets[+$('nv-sheet').value || 0].name;
      var ws = XT.aoaToSheet(st.out);
      var fmt = st.formats || {};
      Object.keys(fmt).forEach(function (ci) {
        for (var r = 0; r < st.out.length; r++) {
          var addr = XLSX.utils.encode_cell({ c: +ci, r: r });
          if (ws[addr] && ws[addr].t === 'n') ws[addr].z = fmt[ci];
        }
      });
      var wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, XT.safeSheetName(name));
      U.download('ناتج - تقريب وتنسيق.xlsx', new Uint8Array(XT.writeWorkbook(wb)),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });

    /* حاسبة النسبة */
    function showPercent(boxId, res, kind) {
      var box = $(boxId);
      if (res.error) { box.innerHTML = '<p class="err">' + U.esc(res.error) + '</p>'; return; }
      var steps = (res.steps || []).map(function (s) { return '<li>' + U.esc(s) + '</li>'; }).join('');
      var label = kind === 'amount' ? 'المبلغ' : 'النسبة';
      box.innerHTML = '<div class="stats" style="margin-top:10px"><div class="stat"><b>' + U.esc(formatResult(res.value, kind)) + '</b><span>' + label + '</span></div></div>' +
        '<ul style="margin:8px 0 0;padding-inline-start:20px">' + steps + '</ul>';
    }
    function formatResult(v, kind) {
      if (typeof v !== 'number') return String(v);
      if (kind === 'amount') return num(v);
      var pct = v * 100;
      return (Math.abs(pct) < 1000 ? pct.toFixed(2) + '%' : pct.toFixed(1) + '%');
    }

    $('nv-p1-go').addEventListener('click', function () {
      showPercent('nv-p1-out', XTN.percentOf($('nv-p1-part').value, $('nv-p1-total').value), 'ratio');
    });
    $('nv-p2-go').addEventListener('click', function () {
      showPercent('nv-p2-out', XTN.percentChange($('nv-p2-old').value, $('nv-p2-new').value), 'ratio');
    });
    $('nv-p3-go').addEventListener('click', function () {
      showPercent('nv-p3-out', XTN.percentAdd($('nv-p3-total').value, $('nv-p3-pct').value), 'amount');
    });

    /* الوحدات */
    $('nv-cat').addEventListener('change', fillUnits);
    $('nv-from').addEventListener('change', updateRateLabel);
    $('nv-to').addEventListener('change', updateRateLabel);
    function updateRateLabel() {
      var el = $('nv-rateLabel');
      if (!el) return;
      el.textContent = 'معدل التحويل: 1 ' + $('nv-from').value + ' = كام ' + $('nv-to').value + '؟';
    }
    $('nv-u-go').addEventListener('click', function () {
      var cat = $('nv-cat').value;
      var res = XTN.convertUnit($('nv-value').value, cat, $('nv-from').value, $('nv-to').value, $('nv-rate').value);
      var box = $('nv-u-out');
      if (res.error) { box.innerHTML = '<p class="err">' + U.esc(res.error) + '</p>'; return; }
      box.innerHTML = '<div class="stats" style="margin-top:10px"><div class="stat"><b>' + U.esc(num(res.value)) + '</b><span>' + U.esc($('nv-to').value) + '</span></div></div>' +
        '<ul style="margin:8px 0 0;padding-inline-start:20px">' + (res.steps || []).map(function (s) { return '<li>' + U.esc(s) + '</li>'; }).join('') + '</ul>';
    });
    function num(v) {
      if (!isFinite(v)) return '—';
      var s = Math.abs(v) >= 1000 ? v.toFixed(2) : v.toFixed(4);
      return s.replace(/\.?0+$/, '').replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    }

    fillUnits();
  }

  window.XTUI_INIT8 = function () { init(); };
  window.XTNV_MODE = applyMode;
})();
/* أدوات إكسل — واجهة بيانات تجريبية: بيانات وهمية، أرقام متسلسلة، نموذج إدخال. */
(function () {
  'use strict';
  var U = window.__UI, XT = window.XT, XTG = window.XTG;
  var $ = U.$;

  var MODES = {
    fakedata: { title: 'توليد بيانات وهمية', sub: 'أسماء وأرقام وتواريخ عشوائية لملف تجريبي — مفيش بيانات حقيقية لأي حد.' },
    sequence: { title: 'أرقام متسلسلة', sub: 'ترقيم صفوف، أو تواريخ متتابعة بخطوة تختارها (يوم/أسبوع/شهر/سنة).' },
    template: { title: 'نموذج إدخال جاهز', sub: 'ملف فيه العناوين وقوائم منسدلة جاهزة، تكتب فيه على طول من غير ما تكتب القيم بإيدك.' }
  };

  var st = { mode: 'fakedata', out: null };

  var ORDER = ['name', 'email', 'phone', 'city', 'dept', 'date', 'amount', 'int', 'percent', 'status', 'code'];

  function applyMode(mode) {
    st.mode = MODES[mode] ? mode : 'fakedata';
    $('gn-title').textContent = MODES[st.mode].title;
    $('gn-sub').textContent = MODES[st.mode].sub;
    $('gn-fake').hidden = st.mode !== 'fakedata';
    $('gn-seq').hidden = st.mode !== 'sequence';
    $('gn-tpl').hidden = st.mode !== 'template';
    $('gn-results').hidden = true;
  }

  function cols() {
    return Array.prototype.slice.call($('gn-cols').querySelectorAll('input[type=checkbox]'))
      .filter(function (c) { return c.checked; })
      .map(function (c) { return { key: c.value, title: XTG.TYPES[c.value] }; });
  }

  function seqUnit() { $('gn-unitField').hidden = $('gn-seqKind').value !== 'dates'; }

  function init() {
    var box = $('gn-cols');
    ORDER.forEach(function (k, i) {
      var lab = document.createElement('label');
      lab.className = 'chk';
      lab.innerHTML = '<input type="checkbox" value="' + k + '"' + (i < 4 ? ' checked' : '') + '><span>' + U.esc(XTG.TYPES[k]) + '</span>';
      box.appendChild(lab);
    });

    $('gn-seqKind').addEventListener('change', seqUnit);
    seqUnit();

    $('gn-fakeGo').addEventListener('click', function () {
      var list = cols();
      if (!list.length) { U.showErr('gn-error', 'اختار عمود واحد على الأقل.'); return; }
      U.showErr('gn-error', '');
      var res = XTG.fakeData({ rows: +$('gn-rows').value || 20, seed: +$('gn-seed').value || 42, cols: list });
      st.out = { rows: res.rows, name: 'بيانات تجريبية' };
      U.stats('gn-stats', [
        { value: res.report.rows, label: 'صف', good: true },
        { value: res.report.cols, label: 'عمود' }
      ]);
      $('gn-resSub').textContent = 'اتولد ' + res.report.rows + ' صف في ' + res.report.cols + ' عمود. نفس البذرة بتطلع نفس البيانات كل مرة.';
      $('gn-preview').innerHTML = U.previewTable(res.rows, 8, 8);
      $('gn-results').hidden = false;
    });

    $('gn-seqGo').addEventListener('click', function () {
      var kind = $('gn-seqKind').value;
      var res = XTG.sequence({
        kind: kind,
        count: +$('gn-count').value || 10,
        start: $('gn-start').value,
        step: $('gn-step').value,
        unit: $('gn-unit').value,
        prefix: $('gn-prefix').value,
        title: $('gn-seqTitle').value || 'م'
      });
      st.out = { rows: res.rows, name: 'متسلسلة' };
      U.stats('gn-stats', [{ value: res.report.count, label: 'قيمة', good: true }]);
      $('gn-resSub').textContent = kind === 'dates' ? 'تواريخ متتابعة، أولها ' + (res.rows[1] ? res.rows[1][0] : '') + '.'
        : 'أرقام متتابعة، أولها ' + (res.rows[1] ? res.rows[1][0] : '') + '.';
      $('gn-preview').innerHTML = U.previewTable(res.rows, 12, 3);
      $('gn-results').hidden = false;
    });

    $('gn-tplGo').addEventListener('click', function () {
      var lines = $('gn-fields').value.split('\n').map(function (l) { return l.trim(); }).filter(Boolean);
      if (!lines.length) { U.showErr('gn-error2', 'اكتب عمود واحد على الأقل.'); return; }
      var fields = lines.map(function (line) {
        var parts = line.split('|');
        var title = parts[0].trim();
        var list = (parts[1] || '').split(/[,،]/).map(function (s) { return s.trim(); }).filter(Boolean);
        return { title: title, list: list };
      });
      U.showErr('gn-error2', '');
      var res = XTG.buildTemplateXlsx({ fields: fields });
      st.out = { bytes: res.bytes, name: 'نموذج إدخال' };
      U.stats('gn-stats', [
        { value: res.report.fields, label: 'عمود', good: true },
        { value: res.report.validations, label: 'قائمة منسدلة' }
      ]);
      $('gn-resSub').textContent = 'النموذج جاهز: ' + res.report.fields + ' عمود، منهم ' + res.report.validations + ' بقائمة منسدلة. القيم نفسها في شيت «القوائم» عشان تعدّلها بسهولة.';
      $('gn-preview').innerHTML = U.previewTable([fields.map(function (f) { return f.title; })].concat([fields.map(function () { return ''; })]), 4, 8);
      $('gn-results').hidden = false;
    });

    $('gn-dl').addEventListener('click', function () {
      if (!st.out) return;
      var data = st.out.bytes ? st.out.bytes : new Uint8Array(XT.writeWorkbook(XT.wbFromSheets([{ name: st.out.name, rows: st.out.rows }])));
      U.download(st.out.name + '.xlsx', new Uint8Array(data), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });
  }

  window.XTUI_INIT9 = function () { init(); };
  window.XTGN_MODE = applyMode;
})();
