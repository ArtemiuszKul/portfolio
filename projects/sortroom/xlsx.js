/*
 * Small Excel reader and writer, no libraries.
 *   Xlsx.write([{ name, rows, widths }])  -> Blob (.xlsx)
 *   Xlsx.read(File)                       -> Promise<{ columns, rows }>   (.xlsx, .csv, .txt)
 * Files are handled in the browser only and never uploaded anywhere.
 */
(function () {
  "use strict";

  var MAX_BYTES = 5 * 1024 * 1024;
  var MAX_XML = 60 * 1024 * 1024; // unpacked size of one sheet
  var MAX_ROWS = 20000;
  var MAX_COLS = 60;

  // ---- Writer ---------------------------------------------------------------
  var crcTable = null;
  function crc32(bytes) {
    if (!crcTable) {
      crcTable = [];
      for (var n = 0; n < 256; n++) {
        var c = n;
        for (var k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        crcTable[n] = c >>> 0;
      }
    }
    var crc = 0xffffffff;
    for (var i = 0; i < bytes.length; i++) crc = crcTable[(crc ^ bytes[i]) & 255] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  }

  // Zip archive without compression: enough for small sheets.
  function zip(files) {
    var enc = new TextEncoder();
    var parts = [];
    var central = [];
    var offset = 0;
    files.forEach(function (f) {
      var name = enc.encode(f.name);
      var data = enc.encode(f.text);
      var crc = crc32(data);
      var head = new DataView(new ArrayBuffer(30));
      head.setUint32(0, 0x04034b50, true);
      head.setUint16(4, 20, true);
      head.setUint16(6, 0x0800, true); // UTF-8 names
      head.setUint16(12, 0x21, true); // 1980-01-01
      head.setUint32(14, crc, true);
      head.setUint32(18, data.length, true);
      head.setUint32(22, data.length, true);
      head.setUint16(26, name.length, true);
      parts.push(new Uint8Array(head.buffer), name, data);

      var dir = new DataView(new ArrayBuffer(46));
      dir.setUint32(0, 0x02014b50, true);
      dir.setUint16(4, 20, true);
      dir.setUint16(6, 20, true);
      dir.setUint16(8, 0x0800, true);
      dir.setUint16(14, 0x21, true);
      dir.setUint32(16, crc, true);
      dir.setUint32(20, data.length, true);
      dir.setUint32(24, data.length, true);
      dir.setUint16(28, name.length, true);
      dir.setUint32(42, offset, true);
      central.push(new Uint8Array(dir.buffer), name);
      offset += 30 + name.length + data.length;
    });
    var size = central.reduce(function (s, p) { return s + p.length; }, 0);
    var end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, files.length, true);
    end.setUint16(10, files.length, true);
    end.setUint32(12, size, true);
    end.setUint32(16, offset, true);
    return new Blob(parts.concat(central, [new Uint8Array(end.buffer)]), {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
  }

  function xml(s) {
    return String(s)
      .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "")
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  function colName(i) {
    var s = "";
    for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
    return s;
  }

  function sheetXml(sheet) {
    var out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';
    out += '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>';
    if (sheet.widths) {
      out += "<cols>" + sheet.widths.map(function (w, i) {
        return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>';
      }).join("") + "</cols>";
    }
    out += "<sheetData>";
    sheet.rows.forEach(function (row, r) {
      out += '<row r="' + (r + 1) + '">';
      row.forEach(function (v, c) {
        if (v === null || v === undefined || v === "") return;
        var ref = colName(c) + (r + 1);
        var style = r === 0 ? ' s="1"' : "";
        if (typeof v === "number" && isFinite(v)) out += '<c r="' + ref + '"' + style + "><v>" + v + "</v></c>";
        else out += '<c r="' + ref + '"' + style + ' t="inlineStr"><is><t xml:space="preserve">' + xml(v) + "</t></is></c>";
      });
      out += "</row>";
    });
    return out + "</sheetData></worksheet>";
  }

  function write(sheets) {
    var ns = "http://schemas.openxmlformats.org/";
    var head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    var files = [
      { name: "[Content_Types].xml", text: head + '<Types xmlns="' + ns + 'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + sheets.map(function (s, i) { return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join("") + "</Types>" },
      { name: "_rels/.rels", text: head + '<Relationships xmlns="' + ns + 'package/2006/relationships"><Relationship Id="rId1" Type="' + ns + 'officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
      { name: "xl/workbook.xml", text: head + '<workbook xmlns="' + ns + 'spreadsheetml/2006/main" xmlns:r="' + ns + 'officeDocument/2006/relationships"><sheets>' + sheets.map(function (s, i) { return '<sheet name="' + xml(s.name.replace(/[\\/?*[\]:]/g, " ").slice(0, 31)) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join("") + "</sheets></workbook>" },
      { name: "xl/_rels/workbook.xml.rels", text: head + '<Relationships xmlns="' + ns + 'package/2006/relationships">' + sheets.map(function (s, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="' + ns + 'officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>'; }).join("") + '<Relationship Id="rId' + (sheets.length + 1) + '" Type="' + ns + 'officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
      { name: "xl/styles.xml", text: head + '<styleSheet xmlns="' + ns + 'spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1D1D1D"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>' },
    ];
    sheets.forEach(function (s, i) {
      files.push({ name: "xl/worksheets/sheet" + (i + 1) + ".xml", text: sheetXml(s) });
    });
    return zip(files);
  }

  function download(name, sheets) {
    var url = URL.createObjectURL(write(sheets));
    var a = document.createElement("a");
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }

  // ---- Reader ---------------------------------------------------------------
  function fail(code) {
    var e = new Error(code);
    e.code = code;
    return e;
  }

  async function inflate(bytes) {
    var reader = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw")).getReader();
    var chunks = [];
    var total = 0;
    for (;;) {
      var step = await reader.read();
      if (step.done) break;
      total += step.value.length;
      if (total > MAX_XML) {
        reader.cancel();
        throw fail("big");
      }
      chunks.push(step.value);
    }
    var out = new Uint8Array(total);
    var at = 0;
    chunks.forEach(function (c) { out.set(c, at); at += c.length; });
    return out;
  }

  // Returns a function: name -> Promise<string|null>
  function openZip(buffer) {
    var view = new DataView(buffer);
    var bytes = new Uint8Array(buffer);
    var end = -1;
    for (var i = buffer.byteLength - 22; i >= 0 && i > buffer.byteLength - 66000; i--) {
      if (view.getUint32(i, true) === 0x06054b50) { end = i; break; }
    }
    if (end < 0) throw fail("format");
    var count = view.getUint16(end + 10, true);
    var pos = view.getUint32(end + 16, true);
    var dec = new TextDecoder();
    var entries = {};
    for (var n = 0; n < count; n++) {
      if (view.getUint32(pos, true) !== 0x02014b50) throw fail("format");
      var nameLen = view.getUint16(pos + 28, true);
      entries[dec.decode(bytes.subarray(pos + 46, pos + 46 + nameLen)).replace(/^\//, "")] = {
        method: view.getUint16(pos + 10, true),
        size: view.getUint32(pos + 20, true),
        at: view.getUint32(pos + 42, true),
      };
      pos += 46 + nameLen + view.getUint16(pos + 30, true) + view.getUint16(pos + 32, true);
    }
    return async function (name) {
      var e = Object.prototype.hasOwnProperty.call(entries, name) ? entries[name] : null;
      if (!e) return null;
      var start = e.at + 30 + view.getUint16(e.at + 26, true) + view.getUint16(e.at + 28, true);
      var raw = bytes.subarray(start, start + e.size);
      if (e.method === 8) raw = await inflate(raw);
      else if (e.method !== 0) throw fail("format");
      return dec.decode(raw);
    };
  }

  function parseXml(text) {
    return new DOMParser().parseFromString(text, "application/xml");
  }
  function tags(node, name) {
    return Array.prototype.slice.call(node.getElementsByTagNameNS("*", name));
  }
  function textOf(node) {
    // Phonetic hints (<rPh>) are not part of the value.
    return tags(node, "t").filter(function (t) { return t.parentNode.localName !== "rPh"; })
      .map(function (t) { return t.textContent; }).join("");
  }

  function excelDate(n) {
    var d = new Date(Math.round((n - 25569) * 86400000));
    return isNaN(d) ? n : d.toISOString().slice(0, 10);
  }

  async function readXlsx(buffer) {
    var file = openZip(buffer);
    var wbText = await file("xl/workbook.xml");
    if (!wbText) throw fail("format");
    var first = tags(parseXml(wbText), "sheet")[0];
    if (!first) throw fail("empty");
    var rid = first.getAttribute("r:id") || first.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    var target = "worksheets/sheet1.xml";
    var rels = await file("xl/_rels/workbook.xml.rels");
    if (rels) {
      tags(parseXml(rels), "Relationship").forEach(function (r) {
        if (r.getAttribute("Id") === rid) target = r.getAttribute("Target");
      });
    }
    var path = target.charAt(0) === "/" ? target.slice(1) : "xl/" + target;
    var sheetText = await file(path);
    if (!sheetText) throw fail("format");

    var shared = [];
    var sst = await file("xl/sharedStrings.xml");
    if (sst) shared = tags(parseXml(sst), "si").map(textOf);

    // Which cell styles are dates
    var dateStyle = {};
    var styles = await file("xl/styles.xml");
    if (styles) {
      var st = parseXml(styles);
      var custom = {};
      tags(st, "numFmt").forEach(function (f) {
        var code = (f.getAttribute("formatCode") || "").replace(/"[^"]*"|\[[^\]]*\]/g, "");
        if (/[yd]/i.test(code)) custom[f.getAttribute("numFmtId")] = true;
      });
      var xfs = tags(st, "cellXfs")[0];
      if (xfs) tags(xfs, "xf").forEach(function (x, i) {
        var id = Number(x.getAttribute("numFmtId"));
        if ((id >= 14 && id <= 17) || id === 22 || custom[id]) dateStyle[i] = true;
      });
    }

    var grid = [];
    var rowNodes = tags(parseXml(sheetText), "row");
    if (rowNodes.length > MAX_ROWS) throw fail("big");
    rowNodes.forEach(function (row) {
      var line = [];
      var next = 0;
      tags(row, "c").forEach(function (c) {
        var ref = (c.getAttribute("r") || "").replace(/\d+/g, "");
        var col = next;
        if (ref) {
          col = 0;
          for (var i = 0; i < ref.length; i++) col = col * 26 + ref.charCodeAt(i) - 64;
          col -= 1;
        }
        next = col + 1;
        if (col >= MAX_COLS) return;
        var type = c.getAttribute("t");
        var v = tags(c, "v")[0];
        var raw = v ? v.textContent : "";
        var value = "";
        if (type === "s") value = shared[Number(raw)] || "";
        else if (type === "inlineStr") value = textOf(c);
        else if (type === "str" || type === "e") value = raw;
        else if (type === "b") value = raw === "1" ? "TRUE" : "FALSE";
        else if (raw !== "") value = dateStyle[c.getAttribute("s")] ? excelDate(Number(raw)) : Number(raw);
        line[col] = value;
      });
      line.no = Number(row.getAttribute("r")) || grid.length + 1; // real row number in Excel
      grid.push(line);
    });
    return grid;
  }

  function readCsv(buffer) {
    var text;
    try {
      text = new TextDecoder("utf-8", { fatal: true }).decode(buffer);
    } catch (e) {
      text = new TextDecoder("windows-1250").decode(buffer); // old Polish exports
    }
    text = text.replace(/^\ufeff/, "");
    var firstLine = text.split(/\r?\n/, 1)[0];
    var sep = [";", "\t", ","].sort(function (a, b) { return firstLine.split(b).length - firstLine.split(a).length; })[0];
    var grid = [[]];
    var cell = "";
    var quoted = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (quoted) {
        if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; }
        else if (ch === '"') quoted = false;
        else cell += ch;
      } else if (ch === '"' && cell === "") quoted = true;
      else if (ch === sep) { grid[grid.length - 1].push(cell); cell = ""; }
      else if (ch === "\n") {
        grid[grid.length - 1].push(cell);
        cell = "";
        if (grid.length > MAX_ROWS) throw fail("big");
        grid.push([]);
      } else if (ch !== "\r") cell += ch;
    }
    grid[grid.length - 1].push(cell);
    // "1 234,50" and "1234.50" become numbers; long codes (EAN) and codes with a leading zero stay text.
    return grid.map(function (row) {
      return row.slice(0, MAX_COLS).map(function (v) {
        var s = v.trim().replace(/[\u00a0 ](?=\d{3}(\D|$))/g, "");
        return /^-?(0|[1-9]\d{0,10})([.,]\d+)?$/.test(s) ? Number(s.replace(",", ".")) : v.trim();
      });
    });
  }

  function isEmpty(v) {
    return v === undefined || v === null || String(v).trim() === "";
  }

  async function read(file) {
    if (file.size > MAX_BYTES) throw fail("big");
    var buffer = await file.arrayBuffer();
    var sig = new Uint8Array(buffer.slice(0, 2));
    var isZip = sig[0] === 0x50 && sig[1] === 0x4b;
    if (!isZip && !/\.(csv|txt|tsv)$/i.test(file.name)) throw fail("format");
    var grid;
    try {
      grid = isZip ? await readXlsx(buffer) : readCsv(buffer);
    } catch (e) {
      throw e.code ? e : fail("format");
    }
    // The header is the first row with the most filled cells among the first ten.
    var filled = grid.slice(0, 10).map(function (r) {
      var n = 0;
      for (var i = 0; i < r.length; i++) if (!isEmpty(r[i])) n++;
      return n;
    });
    var head = filled.indexOf(Math.max.apply(null, filled.concat(0)));
    if (head < 0 || !filled[head]) throw fail("empty");
    var width = Math.max.apply(null, grid.slice(head, head + 200).map(function (r) { return r.length; }));
    var columns = [];
    for (var c = 0; c < width; c++) columns.push(isEmpty(grid[head][c]) ? colName(c) : String(grid[head][c]).trim());
    var rows = [];
    var numbers = [];
    grid.slice(head + 1).forEach(function (r, i) {
      var line = [];
      var any = false;
      for (var c = 0; c < width; c++) {
        line[c] = isEmpty(r[c]) ? "" : r[c];
        if (line[c] !== "") any = true;
      }
      if (any) {
        rows.push(line);
        numbers.push(r.no || head + 2 + i);
      }
    });
    if (!rows.length) throw fail("empty");
    return { columns: columns, rows: rows, numbers: numbers };
  }

  window.Xlsx = { read: read, write: write, download: download, colName: colName };
})();
