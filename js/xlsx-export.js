/**
 * xlsx-export.js — 純 JavaScript 產生真正的 .xlsx（Office Open XML）檔案
 * 不需任何外部函式庫 / CDN，可在 file:// 離線環境直接執行。
 *
 * 支援：
 *   - XlsxExport.build(spec)                           -> Uint8Array
 *   - XlsxExport.toBlob(spec)                          -> Blob
 *   - XlsxExport.download(filename, spec)              -> Blob
 *   - XlsxExport.buildPageSheet(pageKey, records)      -> sheet spec
 *   - XlsxExport.downloadPage(pageKey, records, opts)  -> Blob（單一工作表）
 *   - XlsxExport.downloadMultiSheets(sheets, fileName) -> Blob（多工作表）
 *   - XlsxExport.downloadDepartment(deptKey, map)      -> Blob（部門多工作表）
 *   - XlsxExport.downloadAll(map)                      -> Blob（全系統 7 工作表）
 */
(function (global) {
  'use strict';

  var NUMERIC_RE = /^-?\d+(\.\d+)?$/;

  /* ---------------- UTF-8 ---------------- */
  function utf8(str) {
    str = String(str);
    if (typeof TextEncoder !== 'undefined') return new TextEncoder().encode(str);
    var bin = unescape(encodeURIComponent(str));
    var out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  /* ---------------- CRC32 ---------------- */
  var CRC_TABLE = (function () {
    var t = new Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    var crc = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    }
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  /* ---------------- ZIP (STORE) ---------------- */
  function dosDateTime(d) {
    var year = d.getFullYear();
    if (year < 1980) year = 1980;
    var time = (d.getHours() << 11) | (d.getMinutes() << 5) | Math.floor(d.getSeconds() / 2);
    var date = ((year - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    return { time: time & 0xFFFF, date: date & 0xFFFF };
  }

  /** files: [{ name: 'path/in/zip', data: Uint8Array }] -> Uint8Array */
  function zipStore(files) {
    var now = dosDateTime(new Date());
    var FLAG_UTF8 = 0x0800;
    var locals = [];
    var centrals = [];
    var offset = 0;

    files.forEach(function (f) {
      var nameBytes = utf8(f.name);
      var data = f.data;
      var crc = crc32(data);
      var size = data.length;

      var lh = new Uint8Array(30 + nameBytes.length);
      var lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, FLAG_UTF8, true);
      lv.setUint16(8, 0, true);
      lv.setUint16(10, now.time, true);
      lv.setUint16(12, now.date, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      var ch = new Uint8Array(46 + nameBytes.length);
      var cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, FLAG_UTF8, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, now.time, true);
      cv.setUint16(14, now.date, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);

      locals.push(lh, data);
      centrals.push(ch);
      offset += lh.length + size;
    });

    var cdSize = 0;
    centrals.forEach(function (c) { cdSize += c.length; });

    var eocd = new Uint8Array(22);
    var ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    var parts = locals.concat(centrals, [eocd]);
    var total = 0;
    parts.forEach(function (p) { total += p.length; });
    var out = new Uint8Array(total);
    var pos = 0;
    parts.forEach(function (p) { out.set(p, pos); pos += p.length; });
    return out;
  }

  /* ---------------- XML helpers ---------------- */
  function xmlEscape(s) {
    return String(s)
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function colName(idx) {
    var s = '';
    idx += 1;
    while (idx > 0) {
      var m = (idx - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      idx = Math.floor((idx - 1) / 26);
    }
    return s;
  }

  function safeSheetName(name, i) {
    var n = String(name || ('Sheet' + (i + 1)))
      .replace(/[:\\\/\?\*\[\]]/g, '-')
      .replace(/^'+|'+$/g, '')
      .trim()
      .slice(0, 31);
    return n || ('Sheet' + (i + 1));
  }

  function safeFileName(name) {
    return String(name || '學生成績紀錄')
      .replace(/[\\\/:*?"<>|]/g, '_')
      .trim();
  }

  function formatDateStamp(d) {
    d = d || new Date();
    var y = d.getFullYear();
    var m = String(d.getMonth() + 1).padStart(2, '0');
    var day = String(d.getDate()).padStart(2, '0');
    return y + m + day;
  }

  function formatDateTime(iso) {
    if (!iso) return '';
    try {
      var d = new Date(iso);
      if (isNaN(d.getTime())) return String(iso);
      var y = d.getFullYear();
      var m = String(d.getMonth() + 1).padStart(2, '0');
      var day = String(d.getDate()).padStart(2, '0');
      var hh = String(d.getHours()).padStart(2, '0');
      var mm = String(d.getMinutes()).padStart(2, '0');
      var ss = String(d.getSeconds()).padStart(2, '0');
      return y + '-' + m + '-' + day + ' ' + hh + ':' + mm + ':' + ss;
    } catch (e) {
      return String(iso);
    }
  }

  /* ---------------- Styles ---------------- */
  var STYLE = {
    'default': 0,
    'header': 1,
    'text': 2,
    'center': 3,
    'number': 4,
    'avg': 5,
    'summary': 6
  };

  var FONT = '<name val="Microsoft JhengHei"/><family val="2"/><charset val="136"/>';
  var STYLES_XML =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<numFmts count="2">' +
        '<numFmt numFmtId="164" formatCode="0.##"/>' +
        '<numFmt numFmtId="165" formatCode="0.00"/>' +
      '</numFmts>' +
      '<fonts count="2">' +
        '<font><sz val="11"/>' + FONT + '</font>' +
        '<font><b/><sz val="11"/>' + FONT + '</font>' +
      '</fonts>' +
      '<fills count="4">' +
        '<fill><patternFill patternType="none"/></fill>' +
        '<fill><patternFill patternType="gray125"/></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/><bgColor indexed="64"/></patternFill></fill>' +
      '</fills>' +
      '<borders count="2">' +
        '<border><left/><right/><top/><bottom/><diagonal/></border>' +
        '<border>' +
          '<left style="thin"><color rgb="FFCBD5E1"/></left>' +
          '<right style="thin"><color rgb="FFCBD5E1"/></right>' +
          '<top style="thin"><color rgb="FFCBD5E1"/></top>' +
          '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>' +
          '<diagonal/>' +
        '</border>' +
      '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="7">' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
        '<xf numFmtId="165" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
        '<xf numFmtId="164" fontId="1" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
      '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '</styleSheet>';

  function styleIndex(s) {
    if (s == null) return 0;
    if (typeof s === 'number') return s;
    return STYLE.hasOwnProperty(s) ? STYLE[s] : 0;
  }

  /* ---------------- Sheet XML ---------------- */
  function sheetXml(sheet, sheetIdx) {
    var rows = sheet.rows || [];
    var maxCol = 0;
    rows.forEach(function (r) { if (r && r.length > maxCol) maxCol = r.length; });
    if (sheet.cols && sheet.cols.length > maxCol) maxCol = sheet.cols.length;
    var dim = 'A1' + (rows.length && maxCol ? ':' + colName(maxCol - 1) + rows.length : '');

    var x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' +
      '<dimension ref="' + dim + '"/>' +
      '<sheetViews><sheetView' + (sheetIdx === 0 ? ' tabSelected="1"' : '') + ' workbookViewId="0">' +
      '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
      '</sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="20"/>';

    if (sheet.cols && sheet.cols.length) {
      x += '<cols>';
      sheet.cols.forEach(function (w, i) {
        if (w) x += '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + Number(w) + '" customWidth="1"/>';
      });
      x += '</cols>';
    }

    x += '<sheetData>';
    rows.forEach(function (row, ri) {
      var rn = ri + 1;
      var h = sheet.rowHeights && sheet.rowHeights[rn];
      x += '<row r="' + rn + '"' + (h ? ' ht="' + Number(h) + '" customHeight="1"' : '') + '>';
      (row || []).forEach(function (cell, ci) {
        if (cell === undefined || cell === null) return;
        var ref = colName(ci) + rn;
        var v = cell, s = 0, f = null;
        if (typeof cell === 'object') {
          v = cell.v;
          s = styleIndex(cell.s);
          f = cell.f || null;
        }
        var sAttr = s ? ' s="' + s + '"' : '';
        if (f) {
          if (typeof v === 'number' && isFinite(v)) {
            x += '<c r="' + ref + '"' + sAttr + '><f>' + xmlEscape(f) + '</f><v>' + v + '</v></c>';
          } else {
            x += '<c r="' + ref + '"' + sAttr + ' t="str"><f>' + xmlEscape(f) + '</f><v></v></c>';
          }
        } else if (typeof v === 'number' && isFinite(v)) {
          x += '<c r="' + ref + '"' + sAttr + ' t="n"><v>' + v + '</v></c>';
        } else if (v === undefined || v === null || v === '') {
          x += '<c r="' + ref + '"' + sAttr + '/>';
        } else {
          x += '<c r="' + ref + '"' + sAttr + ' t="inlineStr"><is><t xml:space="preserve">' +
               xmlEscape(v) + '</t></is></c>';
        }
      });
      x += '</row>';
    });
    x += '</sheetData>';

    if (sheet.merges && sheet.merges.length) {
      x += '<mergeCells count="' + sheet.merges.length + '">';
      sheet.merges.forEach(function (m) { x += '<mergeCell ref="' + xmlEscape(m) + '"/>'; });
      x += '</mergeCells>';
    }

    x += '<printOptions horizontalCentered="1"/>' +
         '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>' +
         '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>' +
         '</worksheet>';
    return x;
  }

  /* ---------------- Workbook ---------------- */
  function build(spec) {
    var sheets = (spec && spec.sheets && spec.sheets.length) ? spec.sheets : [{ name: 'Sheet1', rows: [] }];
    var XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

    var contentTypes = XML_HEAD +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      sheets.map(function (s, i) {
        return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
      }).join('') +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-officedocument.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
      '</Types>';

    var rootRels = XML_HEAD +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
      '</Relationships>';

    var usedNames = {};
    var names = sheets.map(function (s, i) {
      var n = safeSheetName(s.name, i), base = n, k = 2;
      while (usedNames[n.toLowerCase()]) { n = base.slice(0, 28) + '(' + (k++) + ')'; }
      usedNames[n.toLowerCase()] = true;
      return n;
    });

    var workbook = XML_HEAD +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<bookViews><workbookView/></bookViews>' +
      '<sheets>' +
      names.map(function (n, i) {
        return '<sheet name="' + xmlEscape(n) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>';
      }).join('') +
      '</sheets></workbook>';

    var wbRels = XML_HEAD +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheets.map(function (s, i) {
        return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>';
      }).join('') +
      '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    var iso = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
    var core = XML_HEAD +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + xmlEscape((spec && spec.title) || names[0]) + '</dc:title>' +
      '<dc:creator>學生成績登記系統</dc:creator>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + iso + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + iso + '</dcterms:modified>' +
      '</cp:coreProperties>';

    var app = XML_HEAD +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
      'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      '<Application>Microsoft Excel</Application></Properties>';

    var files = [
      { name: '[Content_Types].xml', data: utf8(contentTypes) },
      { name: '_rels/.rels', data: utf8(rootRels) },
      { name: 'docProps/core.xml', data: utf8(core) },
      { name: 'docProps/app.xml', data: utf8(app) },
      { name: 'xl/workbook.xml', data: utf8(workbook) },
      { name: 'xl/_rels/workbook.xml.rels', data: utf8(wbRels) },
      { name: 'xl/styles.xml', data: utf8(STYLES_XML) }
    ];
    sheets.forEach(function (s, i) {
      files.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: utf8(sheetXml(s, i)) });
    });

    return zipStore(files);
  }

  /* ---------------- Grade-System Sheet Builder ---------------- */
  function scoreCell(rawVal) {
    if (rawVal === undefined || rawVal === null) {
      return { v: '', s: 'center' };
    }
    var trimmed = String(rawVal).trim();
    if (!trimmed) {
      return { v: '', s: 'center' };
    }
    if (NUMERIC_RE.test(trimmed)) {
      var num = Number(trimmed);
      if (isFinite(num)) {
        return { v: num, s: 'number' };
      }
    }
    return { v: trimmed, s: 'center' };
  }

  function buildPageSheet(pageKey, records) {
    var schemas = global.GRADE_SCHEMAS;
    if (!schemas) throw new Error('GRADE_SCHEMAS 未載入');
    var schema = schemas.getPage(pageKey);
    if (!schema) throw new Error('未知的頁面代碼：' + pageKey);

    var fields = schema.fields;
    var list = Array.isArray(records) ? records : [];

    var headers = [
      '序號',
      '考試期別',
      '01.就讀學校',
      '02.就讀年級',
      '03.學生姓名'
    ];
    fields.forEach(function (f) { headers.push(f.label); });
    headers.push('總分', '平均', '班排名', '校排名', '其他排名', '登記時間');

    var cols = [7, 18, 16, 13, 12];
    fields.forEach(function () { cols.push(11); });
    cols.push(11, 11, 10, 10, 14, 20);

    var rows = [
      headers.map(function (h) { return { v: h, s: 'header' }; })
    ];

    var startCol = colName(5);
    var endCol = colName(5 + fields.length - 1);

    list.forEach(function (rec, idx) {
      var rowNum = idx + 2;
      var scores = (rec && rec.scores) ? rec.scores : {};
      var row = [
        { v: idx + 1, s: 'center' },
        { v: (rec && rec.examPeriod) || '', s: 'text' },
        { v: (rec && rec.school) || '', s: 'text' },
        { v: (rec && rec.grade) || '', s: 'center' },
        { v: (rec && rec.studentName) || '', s: 'text' }
      ];

      var numSum = 0;
      var numCount = 0;
      fields.forEach(function (f) {
        var raw = scores.hasOwnProperty(f.key) ? scores[f.key] : (rec ? rec[f.key] : '');
        var cell = scoreCell(raw);
        if (typeof cell.v === 'number') {
          numSum += cell.v;
          numCount += 1;
        }
        row.push(cell);
      });

      var rangeRef = startCol + rowNum + ':' + endCol + rowNum;
      var totalFormula = 'IF(COUNT(' + rangeRef + ')>0,SUM(' + rangeRef + '),"")';
      var avgFormula = 'IF(COUNT(' + rangeRef + ')>0,ROUND(AVERAGE(' + rangeRef + '),2),"")';

      row.push({
        f: totalFormula,
        v: numCount > 0 ? Math.round(numSum * 100) / 100 : '',
        s: 'summary'
      });
      row.push({
        f: avgFormula,
        v: numCount > 0 ? Math.round((numSum / numCount) * 100) / 100 : '',
        s: 'avg'
      });
      row.push(scoreCell(rec && rec.classRank));
      row.push(scoreCell(rec && rec.schoolRank));
      row.push(scoreCell(rec && rec.otherRank));
      row.push({
        v: formatDateTime(rec && rec.createdAt),
        s: 'center'
      });

      rows.push(row);
    });

    return {
      name: schema.sheetName,
      cols: cols,
      rowHeights: { 1: 26 },
      rows: rows
    };
  }

  var MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  function toBlob(spec) {
    return new Blob([build(spec)], { type: MIME });
  }

  function download(filename, spec) {
    var blob = toBlob(spec);
    filename = safeFileName(filename || 'export.xlsx');
    if (!/\.xlsx$/i.test(filename)) filename += '.xlsx';

    if (typeof window !== 'undefined' && window.navigator && window.navigator.msSaveOrOpenBlob) {
      window.navigator.msSaveOrOpenBlob(blob, filename);
      return blob;
    }
    if (typeof document !== 'undefined' && typeof URL !== 'undefined' && URL.createObjectURL) {
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url;
      a.download = filename;
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      setTimeout(function () {
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
      }, 1000);
    }
    return blob;
  }

  function downloadPage(pageKey, records, options) {
    var schemas = global.GRADE_SCHEMAS;
    var schema = schemas && schemas.getPage(pageKey);
    if (!schema) throw new Error('未知的頁面代碼：' + pageKey);
    var opts = options || {};
    var sheet = buildPageSheet(pageKey, records);
    var suffix = opts.examPeriod ? ('_' + safeFileName(opts.examPeriod)) : '';
    var fileName = opts.fileName || (schema.fileName + suffix + '_' + formatDateStamp() + '.xlsx');
    return download(fileName, {
      title: schema.title,
      sheets: [sheet]
    });
  }

  function downloadMultiSheets(sheets, fileName) {
    var list = Array.isArray(sheets) ? sheets : [];
    var builtSheets = list.map(function (item) {
      if (item && item.rows) return item;
      if (item && item.pageKey) {
        return buildPageSheet(item.pageKey, item.records || []);
      }
      return { name: 'Sheet', rows: [] };
    });
    var finalName = fileName || ('學生成績彙整_' + formatDateStamp() + '.xlsx');
    return download(finalName, {
      title: finalName.replace(/\.xlsx$/i, ''),
      sheets: builtSheets
    });
  }

  function downloadDepartment(deptKey, recordsByPage) {
    var schemas = global.GRADE_SCHEMAS;
    var store = global.GradeStore;
    var dept = schemas && schemas.getDepartment(deptKey);
    if (!dept) throw new Error('未知的部門代碼：' + deptKey);

    var sheets = dept.pages.map(function (pageKey) {
      var recs = (recordsByPage && recordsByPage[pageKey])
        ? recordsByPage[pageKey]
        : (store ? store.getAll(pageKey) : []);
      return buildPageSheet(pageKey, recs);
    });
    var fileName = dept.fileName + '_' + formatDateStamp() + '.xlsx';
    return downloadMultiSheets(sheets, fileName);
  }

  function downloadAll(recordsByPage) {
    var schemas = global.GRADE_SCHEMAS;
    var store = global.GradeStore;
    if (!schemas) throw new Error('GRADE_SCHEMAS 未載入');

    var sheets = schemas.pageOrder.map(function (pageKey) {
      var recs = (recordsByPage && recordsByPage[pageKey])
        ? recordsByPage[pageKey]
        : (store ? store.getAll(pageKey) : []);
      return buildPageSheet(pageKey, recs);
    });
    var fileName = '學生成績登記系統_全部門彙整_' + formatDateStamp() + '.xlsx';
    return downloadMultiSheets(sheets, fileName);
  }

  var api = {
    build: build,
    toBlob: toBlob,
    download: download,
    buildPageSheet: buildPageSheet,
    downloadPage: downloadPage,
    downloadMultiSheets: downloadMultiSheets,
    downloadDepartment: downloadDepartment,
    downloadAll: downloadAll,
    STYLE: STYLE,
    _crc32: crc32,
    _utf8: utf8,
    _zipStore: zipStore,
    _xmlEscape: xmlEscape,
    _colName: colName,
    _safeSheetName: safeSheetName
  };

  global.XlsxExport = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof window !== 'undefined' ? window : globalThis);
