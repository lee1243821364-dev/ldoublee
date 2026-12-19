/* eslint-disable no-bitwise */
/**
 * 零依赖纯前端 OOXML (.xlsx) 生成引擎
 * 支持：多工作表、动态公式(<f>+<v>预计算缓存，兼容微信/iOS直接预览与WPS/Excel编辑重算)、
 *       字体/字号/加粗/颜色、背景填充、细边框、对齐/换行、数字与日期格式、合并单元格、列宽、行高、冻结窗格
 */
(function (global) {
  'use strict';

  const CRC_TABLE = (function () {
    const tbl = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) {
        c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      }
      tbl[n] = c >>> 0;
    }
    return tbl;
  })();

  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    }
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function utf8Bytes(str) {
    return new TextEncoder().encode(String(str));
  }

  function buildZipStore(files) {
    // files: Array<{ name: string, data: Uint8Array }>
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (let i = 0; i < files.length; i++) {
      const nameBytes = utf8Bytes(files[i].name);
      const data = files[i].data;
      const crc = crc32(data);
      const size = data.length;

      // Local file header (30 bytes + name)
      const lh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);          // version needed 2.0
      lv.setUint16(6, 0x0800, true);      // UTF-8 flag
      lv.setUint16(8, 0, true);           // method 0 = STORE
      lv.setUint16(10, 0, true);          // mod time
      lv.setUint16(12, 0x5921, true);     // mod date
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      localParts.push(lh, data);

      // Central directory header (46 bytes + name)
      const ch = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0x5921, true);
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

      centralParts.push(ch);
      offset += lh.length + size;
    }

    let centralSize = 0;
    for (const c of centralParts) centralSize += c.length;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const total = offset + centralSize + 22;
    const out = new Uint8Array(total);
    let pos = 0;
    for (const p of localParts) { out.set(p, pos); pos += p.length; }
    for (const p of centralParts) { out.set(p, pos); pos += p.length; }
    out.set(eocd, pos);
    return out;
  }

  function escXml(s) {
    return String(s ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function colLetter(colIdx1) {
    let n = colIdx1;
    let s = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function parseCellRef(ref) {
    const m = /^([A-Z]+)(\d+)$/i.exec(String(ref).trim());
    if (!m) return { col: 1, row: 1 };
    const letters = m[1].toUpperCase();
    let col = 0;
    for (let i = 0; i < letters.length; i++) {
      col = col * 26 + (letters.charCodeAt(i) - 64);
    }
    return { col, row: parseInt(m[2], 10) };
  }

  function dateStrToExcelSerial(ymd) {
    const parts = String(ymd).split('-').map(Number);
    if (parts.length !== 3) return null;
    const utc = Date.UTC(parts[0], parts[1] - 1, parts[2]);
    const base = Date.UTC(1899, 11, 30);
    return Math.round((utc - base) / 86400000);
  }

  function normArgb(hex) {
    if (!hex) return null;
    const h = String(hex).replace(/^#/, '').trim().toUpperCase();
    if (h.length === 6) return 'FF' + h;
    if (h.length === 8) return h;
    return null;
  }

  class StyleRegistry {
    constructor() {
      this.numFmts = [];
      this.numFmtMap = new Map();
      this.nextFmtId = 164;

      this.fonts = [];
      this.fontMap = new Map();

      // OOXML 规定前两个 fill 必须是 none 和 gray125
      this.fills = [
        '<fill><patternFill patternType="none"/></fill>',
        '<fill><patternFill patternType="gray125"/></fill>',
      ];
      this.fillMap = new Map([['', 0]]);

      this.borders = [
        '<border><left/><right/><top/><bottom/><diagonal/></border>',
      ];
      this.borderMap = new Map([['none', 0]]);

      this.xfs = [];
      this.xfMap = new Map();

      // 默认 0 号样式
      this.registerStyle({});
    }

    getNumFmtId(fmtCode) {
      if (!fmtCode) return 0;
      if (this.numFmtMap.has(fmtCode)) return this.numFmtMap.get(fmtCode);
      const id = this.nextFmtId++;
      this.numFmtMap.set(fmtCode, id);
      this.numFmts.push({ id, code: fmtCode });
      return id;
    }

    getFontId(font) {
      const name = (font && font.name) || 'Microsoft YaHei';
      const size = (font && font.size) || 10;
      const bold = !!(font && font.bold);
      const color = normArgb(font && font.color) || 'FF000000';
      const key = `${name}|${size}|${bold ? 1 : 0}|${color}`;
      if (this.fontMap.has(key)) return this.fontMap.get(key);
      const xml = `<font>${bold ? '<b/>' : ''}<sz val="${size}"/><color rgb="${color}"/><name val="${escXml(name)}"/></font>`;
      const id = this.fonts.length;
      this.fonts.push(xml);
      this.fontMap.set(key, id);
      return id;
    }

    getFillId(fillHex) {
      const argb = normArgb(fillHex);
      if (!argb) return 0;
      if (this.fillMap.has(argb)) return this.fillMap.get(argb);
      const xml = `<fill><patternFill patternType="solid"><fgColor rgb="${argb}"/><bgColor indexed="64"/></patternFill></fill>`;
      const id = this.fills.length;
      this.fills.push(xml);
      this.fillMap.set(argb, id);
      return id;
    }

    getBorderId(borderSpec) {
      if (!borderSpec) return 0;
      const color = normArgb(borderSpec === true ? 'BFBFBF' : borderSpec.color || 'BFBFBF');
      const style = (typeof borderSpec === 'object' && borderSpec.style) || 'thin';
      const key = `${style}|${color}`;
      if (this.borderMap.has(key)) return this.borderMap.get(key);
      const side = (tag) => `<${tag} style="${style}"><color rgb="${color}"/></${tag}>`;
      const xml = `<border>${side('left')}${side('right')}${side('top')}${side('bottom')}<diagonal/></border>`;
      const id = this.borders.length;
      this.borders.push(xml);
      this.borderMap.set(key, id);
      return id;
    }

    registerStyle(st = {}) {
      const numFmtId = this.getNumFmtId(st.numFmt || '');
      const fontId = this.getFontId(st.font || {});
      const fillId = this.getFillId(st.fill || '');
      const borderId = this.getBorderId(st.border || null);
      const alignH = st.align || '';
      const alignV = st.valign || 'center';
      const wrap = st.wrap ? 1 : 0;
      const key = `${numFmtId}|${fontId}|${fillId}|${borderId}|${alignH}|${alignV}|${wrap}`;
      if (this.xfMap.has(key)) return this.xfMap.get(key);

      const hasAlign = !!(alignH || alignV || wrap);
      const alignXml = hasAlign
        ? `<alignment${alignH ? ` horizontal="${alignH}"` : ''}${alignV ? ` vertical="${alignV}"` : ''}${wrap ? ' wrapText="1"' : ''}/>`
        : '';
      const xfXml = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"`
        + `${numFmtId ? ' applyNumberFormat="1"' : ''}`
        + `${fontId ? ' applyFont="1"' : ''}`
        + `${fillId ? ' applyFill="1"' : ''}`
        + `${borderId ? ' applyBorder="1"' : ''}`
        + `${hasAlign ? ' applyAlignment="1"' : ''}`
        + (alignXml ? `>${alignXml}</xf>` : '/>');

      const id = this.xfs.length;
      this.xfs.push(xfXml);
      this.xfMap.set(key, id);
      return id;
    }

    toXml() {
      const nfXml = this.numFmts.length
        ? `<numFmts count="${this.numFmts.length}">${this.numFmts.map(n => `<numFmt numFmtId="${n.id}" formatCode="${escXml(n.code)}"/>`).join('')}</numFmts>`
        : '';
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
        + nfXml
        + `<fonts count="${this.fonts.length}">${this.fonts.join('')}</fonts>`
        + `<fills count="${this.fills.length}">${this.fills.join('')}</fills>`
        + `<borders count="${this.borders.length}">${this.borders.join('')}</borders>`
        + `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`
        + `<cellXfs count="${this.xfs.length}">${this.xfs.join('')}</cellXfs>`
        + `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>`
        + `</styleSheet>`;
    }
  }

  class SheetBuilder {
    constructor(title, styles) {
      this.title = title;
      this.styles = styles;
      this.rows = new Map(); // row1 -> Map(col1 -> cellObj)
      this.rowHeights = new Map();
      this.colWidths = new Map();
      this.merges = [];
      this.freezeCell = null;
    }

    setRowHeight(r, h) {
      this.rowHeights.set(r, h);
    }

    setColWidth(c, w) {
      this.colWidths.set(c, w);
    }

    freeze(cellRef) {
      this.freezeCell = cellRef;
    }

    merge(r1, c1, r2, c2) {
      this.merges.push(`${colLetter(c1)}${r1}:${colLetter(c2)}${r2}`);
    }

    setCell(r, c, value, styleObj) {
      if (!this.rows.has(r)) this.rows.set(r, new Map());
      const styleId = styleObj ? this.styles.registerStyle(styleObj) : 0;
      this.rows.get(r).set(c, { value, styleId });
    }

    toXml() {
      let viewsXml = '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
      if (this.freezeCell) {
        const fc = parseCellRef(this.freezeCell);
        const xSplit = Math.max(0, fc.col - 1);
        const ySplit = Math.max(0, fc.row - 1);
        let activePane = 'bottomRight';
        if (xSplit === 0) activePane = 'bottomLeft';
        else if (ySplit === 0) activePane = 'topRight';
        viewsXml = `<sheetViews><sheetView workbookViewId="0"><pane`
          + `${xSplit > 0 ? ` xSplit="${xSplit}"` : ''}`
          + `${ySplit > 0 ? ` ySplit="${ySplit}"` : ''}`
          + ` topLeftCell="${this.freezeCell}" activePane="${activePane}" state="frozen"/></sheetView></sheetViews>`;
      }

      let colsXml = '';
      if (this.colWidths.size > 0) {
        const colEntries = Array.from(this.colWidths.entries()).sort((a, b) => a[0] - b[0]);
        colsXml = `<cols>${colEntries.map(([c, w]) => `<col min="${c}" max="${c}" width="${w}" customWidth="1"/>`).join('')}</cols>`;
      }

      const rowNums = Array.from(new Set([...this.rows.keys(), ...this.rowHeights.keys()])).sort((a, b) => a - b);
      const rowXmlList = [];
      for (const r of rowNums) {
        const ht = this.rowHeights.get(r);
        const htAttr = ht ? ` ht="${ht}" customHeight="1"` : '';
        const cellMap = this.rows.get(r);
        if (!cellMap || cellMap.size === 0) {
          rowXmlList.push(`<row r="${r}"${htAttr}/>`);
          continue;
        }
        const cols = Array.from(cellMap.keys()).sort((a, b) => a - b);
        const cellsXml = [];
        for (const c of cols) {
          const { value, styleId } = cellMap.get(c);
          const ref = `${colLetter(c)}${r}`;
          const sAttr = styleId ? ` s="${styleId}"` : '';

          if (value === null || value === undefined || value === '') {
            if (styleId) cellsXml.push(`<c r="${ref}"${sAttr}/>`);
            continue;
          }

          if (typeof value === 'object' && value !== null) {
            if (value.formula !== undefined) {
              const fRaw = String(value.formula).replace(/^=/, '');
              if (!fRaw) {
                if (styleId) cellsXml.push(`<c r="${ref}"${sAttr}/>`);
              } else if (value.result !== undefined && value.result !== null && value.result !== '') {
                if (typeof value.result === 'number' && Number.isFinite(value.result)) {
                  cellsXml.push(`<c r="${ref}"${sAttr}><f>${escXml(fRaw)}</f><v>${value.result}</v></c>`);
                } else {
                  cellsXml.push(`<c r="${ref}"${sAttr} t="str"><f>${escXml(fRaw)}</f><v>${escXml(value.result)}</v></c>`);
                }
              } else {
                cellsXml.push(`<c r="${ref}"${sAttr}><f>${escXml(fRaw)}</f></c>`);
              }
              continue;
            }
            if (value.date !== undefined) {
              const serial = dateStrToExcelSerial(value.date);
              if (serial !== null) {
                cellsXml.push(`<c r="${ref}"${sAttr}><v>${serial}</v></c>`);
              } else if (styleId) {
                cellsXml.push(`<c r="${ref}"${sAttr}/>`);
              }
              continue;
            }
          }

          if (typeof value === 'number' && Number.isFinite(value)) {
            cellsXml.push(`<c r="${ref}"${sAttr}><v>${value}</v></c>`);
          } else {
            const strVal = String(value);
            if (strVal.startsWith('=')) {
              cellsXml.push(`<c r="${ref}"${sAttr}><f>${escXml(strVal.slice(1))}</f></c>`);
            } else {
              cellsXml.push(`<c r="${ref}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${escXml(strVal)}</t></is></c>`);
            }
          }
        }
        rowXmlList.push(`<row r="${r}"${htAttr}>${cellsXml.join('')}</row>`);
      }

      const mergeXml = this.merges.length
        ? `<mergeCells count="${this.merges.length}">${this.merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>`
        : '';

      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
        + viewsXml
        + colsXml
        + `<sheetData>${rowXmlList.join('')}</sheetData>`
        + mergeXml
        + `</worksheet>`;
    }
  }

  class WorkbookBuilder {
    constructor() {
      this.styles = new StyleRegistry();
      this.sheets = [];
    }

    addSheet(title) {
      const safeTitle = String(title || `Sheet${this.sheets.length + 1}`).replace(/[\\/?*[\]:]/g, '_').slice(0, 31);
      const sh = new SheetBuilder(safeTitle, this.styles);
      this.sheets.push(sh);
      return sh;
    }

    toUint8Array() {
      if (this.sheets.length === 0) this.addSheet('Sheet1');
      const files = [];

      const sheetOverrides = this.sheets.map((_, idx) =>
        `<Override PartName="/xl/worksheets/sheet${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
      ).join('');

      const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
        + `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
        + `<Default Extension="xml" ContentType="application/xml"/>`
        + `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`
        + `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`
        + sheetOverrides
        + `</Types>`;

      const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
        + `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>`
        + `</Relationships>`;

      const wbSheets = this.sheets.map((sh, idx) =>
        `<sheet name="${escXml(sh.title)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`
      ).join('');

      const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
        + `<sheets>${wbSheets}</sheets>`
        + `<calcPr calcId="171027" fullCalcOnLoad="1"/>`
        + `</workbook>`;

      const wbRelsItems = this.sheets.map((_, idx) =>
        `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`
      ).join('')
        + `<Relationship Id="rId${this.sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`;

      const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
        + wbRelsItems
        + `</Relationships>`;

      files.push({ name: '[Content_Types].xml', data: utf8Bytes(contentTypes) });
      files.push({ name: '_rels/.rels', data: utf8Bytes(rootRels) });
      files.push({ name: 'xl/workbook.xml', data: utf8Bytes(workbookXml) });
      files.push({ name: 'xl/_rels/workbook.xml.rels', data: utf8Bytes(wbRels) });
      files.push({ name: 'xl/styles.xml', data: utf8Bytes(this.styles.toXml()) });

      this.sheets.forEach((sh, idx) => {
        files.push({ name: `xl/worksheets/sheet${idx + 1}.xml`, data: utf8Bytes(sh.toXml()) });
      });

      return buildZipStore(files);
    }
  }

  function uint8ToBase64(bytes) {
    let binary = '';
    const chunkSize = 0x8000;
    for (let i = 0; i < bytes.length; i += chunkSize) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunkSize));
    }
    return btoa(binary);
  }

  global.XlsxEngine = {
    WorkbookBuilder,
    colLetter,
    uint8ToBase64,
  };
})(window);
