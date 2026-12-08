/* docx.js — 不依賴外部套件的 Word (.docx) 產生器
   用法：DocxEngine.build(blocks) -> Blob
   blocks 支援 title / sub / h / p / pre / table / spacer / signs / pagebreak */
(function (global) {
  'use strict';

  /* ---------------- CRC32 + 無壓縮 ZIP ---------------- */
  var CRC_TABLE = (function () {
    var t = new Uint32Array(256), c, n, k;
    for (n = 0; n < 256; n++) {
      c = n;
      for (k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  var enc = new TextEncoder();

  function dosTime(d) {
    return ((d.getHours() << 11) | (d.getMinutes() << 5) | (Math.floor(d.getSeconds() / 2))) & 0xFFFF;
  }
  function dosDate(d) {
    return (((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate()) & 0xFFFF;
  }

  function Writer() { this.parts = []; this.len = 0; }
  Writer.prototype.bytes = function (u8) { this.parts.push(u8); this.len += u8.length; };
  Writer.prototype.u16 = function (v) { var b = new Uint8Array(2); b[0] = v & 255; b[1] = (v >>> 8) & 255; this.bytes(b); };
  Writer.prototype.u32 = function (v) {
    var b = new Uint8Array(4);
    b[0] = v & 255; b[1] = (v >>> 8) & 255; b[2] = (v >>> 16) & 255; b[3] = (v >>> 24) & 255;
    this.bytes(b);
  };

  function zip(files) {
    var now = new Date(), t = dosTime(now), d = dosDate(now);
    var out = new Writer(), central = [], offset = 0, i;
    for (i = 0; i < files.length; i++) {
      var name = enc.encode(files[i].name);
      var data = typeof files[i].data === 'string' ? enc.encode(files[i].data) : files[i].data;
      var crc = crc32(data);
      central.push({ name: name, crc: crc, size: data.length, offset: offset });
      out.u32(0x04034b50); out.u16(20); out.u16(0x0800); out.u16(0); out.u16(t); out.u16(d);
      out.u32(crc); out.u32(data.length); out.u32(data.length);
      out.u16(name.length); out.u16(0);
      out.bytes(name); out.bytes(data);
      offset += 30 + name.length + data.length;
    }
    var cdStart = offset;
    for (i = 0; i < central.length; i++) {
      var c = central[i];
      out.u32(0x02014b50); out.u16(20); out.u16(20); out.u16(0x0800); out.u16(0);
      out.u16(t); out.u16(d); out.u32(c.crc); out.u32(c.size); out.u32(c.size);
      out.u16(c.name.length); out.u16(0); out.u16(0); out.u16(0); out.u16(0);
      out.u32(0); out.u32(c.offset); out.bytes(c.name);
      offset += 46 + c.name.length;
    }
    out.u32(0x06054b50); out.u16(0); out.u16(0);
    out.u16(central.length); out.u16(central.length);
    out.u32(offset - cdStart); out.u32(cdStart); out.u16(0);
    return new Blob(out.parts, { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  }

  /* ---------------- XML 組裝 ---------------- */
  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&apos;')
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  }

  var CONTENT_W = 9638; // A4 直式、左右各 2cm 的可用寬度（twips）

  function rPr(o) {
    o = o || {};
    var font = o.font || '標楷體';
    var s = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="' +
      esc(font) + '" w:cs="Times New Roman"/>';
    if (o.bold) s += '<w:b/><w:bCs/>';
    if (o.italic) s += '<w:i/>';
    if (o.underline) s += '<w:u w:val="single"/>';
    s += '<w:sz w:val="' + (o.size || 24) + '"/><w:szCs w:val="' + (o.size || 24) + '"/>';
    if (o.color) s += '<w:color w:val="' + o.color + '"/>';
    if (o.spacing) s += '<w:spacing w:val="' + o.spacing + '"/>';
    s += '</w:rPr>';
    return s;
  }

  function pPr(o) {
    o = o || {};
    var s = '<w:pPr>';
    if (o.align) s += '<w:jc w:val="' + o.align + '"/>';
    s += '<w:spacing w:before="' + (o.before == null ? 0 : o.before) +
      '" w:after="' + (o.after == null ? 60 : o.after) +
      '" w:line="' + (o.line || 300) + '" w:lineRule="auto"/>';
    if (o.indent) s += '<w:ind w:firstLine="' + o.indent + '"/>';
    if (o.hanging) s += '<w:ind w:left="' + o.hanging + '" w:hanging="' + o.hanging + '"/>';
    s += '<w:widowControl/></w:pPr>';
    return s;
  }

  function para(text, po, ro) {
    var runs = String(text == null ? '' : text).split('\n');
    var body = '';
    for (var i = 0; i < runs.length; i++) {
      if (i) body += '<w:r>' + rPr(ro) + '<w:br/></w:r>';
      body += '<w:r>' + rPr(ro) + '<w:t xml:space="preserve">' + esc(runs[i]) + '</w:t></w:r>';
    }
    return '<w:p>' + pPr(po) + body + '</w:p>';
  }

  function tableXml(block) {
    var rows = block.rows || [];
    var widths = block.widths || null;
    var cols = 0, r, c;
    for (r = 0; r < rows.length; r++) {
      var n = 0;
      for (c = 0; c < rows[r].length; c++) n += (rows[r][c] && rows[r][c].span) || 1;
      if (n > cols) cols = n;
    }
    if (!cols) return '';
    var dxa = [];
    if (widths && widths.length === cols) {
      for (c = 0; c < cols; c++) dxa.push(Math.round(CONTENT_W * widths[c] / 100));
    } else {
      for (c = 0; c < cols; c++) dxa.push(Math.round(CONTENT_W / cols));
    }
    var border = block.borderless
      ? '<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>'
      : '<w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="444444"/><w:left w:val="single" w:sz="6" w:space="0" w:color="444444"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="444444"/><w:right w:val="single" w:sz="6" w:space="0" w:color="444444"/><w:insideH w:val="single" w:sz="6" w:space="0" w:color="444444"/><w:insideV w:val="single" w:sz="6" w:space="0" w:color="444444"/></w:tblBorders>';

    var xml = '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>' + border +
      '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="90" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>';
    for (c = 0; c < cols; c++) xml += '<w:gridCol w:w="' + dxa[c] + '"/>';
    xml += '</w:tblGrid>';

    for (r = 0; r < rows.length; r++) {
      xml += '<w:tr>';
      var pos = 0;
      for (c = 0; c < rows[r].length; c++) {
        var cell = rows[r][c] || {};
        var span = cell.span || 1, w = 0;
        for (var k = 0; k < span; k++) w += dxa[Math.min(pos + k, cols - 1)];
        pos += span;
        xml += '<w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/>';
        if (span > 1) xml += '<w:gridSpan w:val="' + span + '"/>';
        if (cell.head) xml += '<w:shd w:val="clear" w:color="auto" w:fill="EFEFEF"/>';
        xml += '<w:vAlign w:val="center"/></w:tcPr>';
        xml += para(cell.text, { align: cell.align || 'left', after: 0, line: 280 },
          { bold: !!cell.bold || !!cell.head, size: cell.size || 22 });
        xml += '</w:tc>';
      }
      xml += '</w:tr>';
    }
    return xml + '</w:tbl>' + para('', { after: 60, size: 10 });
  }

  function blockXml(b) {
    switch (b.type) {
      case 'title':
        return para(b.text, { align: 'center', after: 80, line: 320 },
          { bold: true, size: b.size || 32, spacing: 60 });
      case 'sub':
        return para(b.text, { align: 'center', after: 200 }, { size: 20, color: '555555' });
      case 'h':
        return para(b.text, { before: 160, after: 60 }, { bold: true, size: b.size || 26 });
      case 'p':
        return para(b.text, { align: b.align || 'both', indent: b.indent === 0 ? 0 : (b.indent || 0), after: b.after == null ? 80 : b.after },
          { bold: !!b.bold, size: b.size || 24 });
      case 'pre':
        return para(b.text, { align: 'both', after: 80 }, { size: b.size || 24 });
      case 'table':
        return tableXml(b);
      case 'spacer':
        return para('', { after: b.after == null ? 160 : b.after, size: 12 });
      case 'pagebreak':
        return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
      case 'signs': {
        var items = b.items || [], row = [];
        for (var i = 0; i < items.length; i++) {
          row.push({ text: items[i], size: 24, align: 'left' });
        }
        return tableXml({ rows: [row], borderless: true });
      }
      default:
        return '';
    }
  }

  function documentXml(blocks, opts) {
    var body = '';
    for (var i = 0; i < blocks.length; i++) {
      if (blocks[i]) body += blockXml(blocks[i]);
    }
    var foot = opts && opts.footer ? opts.footer : '';
    if (foot) body += para(foot, { align: 'center', before: 240, after: 0 }, { size: 18, color: '777777' });
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:body>' + body +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/>' +
      '<w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>';
  }

  var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:docDefaults><w:rPrDefault><w:rPr>' +
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="標楷體" w:cs="Times New Roman"/>' +
    '<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:after="60" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
    '</w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    '</w:styles>';

  var CONTENT_TYPES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    '</Types>';

  var RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
    '</Relationships>';

  var DOC_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>';

  function coreXml(title) {
    var iso = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(title || '行政文書') + '</dc:title>' +
      '<dc:creator>新竹社會創新基地 行政文書系統</dc:creator>' +
      '<cp:lastModifiedBy>新竹社會創新基地 行政文書系統</cp:lastModifiedBy>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + iso + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + iso + '</dcterms:modified>' +
      '</cp:coreProperties>';
  }

  var APP_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    '<Application>Microsoft Office Word</Application></Properties>';

  function build(blocks, opts) {
    opts = opts || {};
    return zip([
      { name: '[Content_Types].xml', data: CONTENT_TYPES },
      { name: '_rels/.rels', data: RELS },
      { name: 'docProps/core.xml', data: coreXml(opts.title) },
      { name: 'docProps/app.xml', data: APP_XML },
      { name: 'word/_rels/document.xml.rels', data: DOC_RELS },
      { name: 'word/styles.xml', data: STYLES },
      { name: 'word/document.xml', data: documentXml(blocks, opts) }
    ]);
  }

  global.DocxEngine = { build: build, escapeXml: esc };
})(window);
