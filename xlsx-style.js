/* ============================================================================
 * NewtOffice OOXML Style Engine (xlsx-style.js)
 * Extracts full .xlsx visual formatting using JSZip + DOMParser:
 * - Theme color scheme + HSL tint transform (xl/theme/theme1.xml)
 * - Indexed 64-color palette & AARRGGBB/RRGGBB colors
 * - Fonts (name, pt size, bold, italic, underline, strike, color)
 * - Solid fills (patternType="solid"; safely ignores none/gray125)
 * - Per-side borders (thin/medium/thick/dashed/dotted/double + color)
 * - Alignments (horizontal, vertical, wrapText)
 * - Merged cells (colspan/rowspan), column widths & row heights
 * - Built-in & custom number formats (currency, percent, decimals, Excel dates)
 * ============================================================================ */
(function (root) {
  'use strict';

  const DEFAULT_THEME_PALETTE = [
    '#FFFFFF', '#000000', '#EEECE1', '#1F497D',
    '#4F81BD', '#C0504D', '#9BBB59', '#8064A2',
    '#4BACC6', '#F79646', '#0000FF', '#800080',
  ];

  // Standard OOXML 64-entry indexed color palette
  const INDEXED_COLORS = [
    '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
    '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
    '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080',
    '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF',
    '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF',
    '#00CCFF', '#CCFFFF', '#CCFFCC', '#FFFF99', '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99',
    '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600', '#666699', '#969696',
    '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333',
  ];

  const BUILTIN_NUMFMTS = {
    0: 'General',
    1: '0',
    2: '0.00',
    3: '#,##0',
    4: '#,##0.00',
    5: '$#,##0;($#,##0)',
    6: '$#,##0;[Red]($#,##0)',
    7: '$#,##0.00;($#,##0.00)',
    8: '$#,##0.00;[Red]($#,##0.00)',
    9: '0%',
    10: '0.00%',
    11: '0.00E+00',
    12: '# ?/?',
    13: '# ??/??',
    14: 'yyyy-mm-dd',
    15: 'd-mmm-yy',
    16: 'd-mmm',
    17: 'mmm-yy',
    18: 'h:mm AM/PM',
    19: 'h:mm:ss AM/PM',
    20: 'h:mm',
    21: 'h:mm:ss',
    22: 'yyyy-mm-dd h:mm',
    27: 'yyyy-mm-dd',
    28: 'yyyy-mm-dd',
    29: 'yyyy-mm-dd',
    30: 'm/d/yy',
    31: 'yyyy"년" m"월" d"일"',
    32: 'h"시" mm"분"',
    33: 'h"시" mm"분" ss"초"',
    34: 'yyyy-mm-dd',
    35: 'yyyy-mm-dd',
    36: 'yyyy-mm-dd',
    37: '#,##0 ;(#,##0)',
    38: '#,##0 ;[Red](#,##0)',
    39: '#,##0.00;(#,##0.00)',
    40: '#,##0.00;[Red](#,##0.00)',
    41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
    45: 'mm:ss',
    46: '[h]:mm:ss',
    47: 'mmss.0',
    48: '##0.0E+0',
    49: '@',
  };

  const DATE_BUILTIN_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]);

  const THEME_TAG_ORDER = [
    'lt1', 'dk1', 'lt2', 'dk2',
    'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
    'hlink', 'folHlink',
  ];

  function clampByte(n) {
    return Math.max(0, Math.min(255, Math.round(n)));
  }

  function rgbToHex(r, g, b) {
    return '#' + [r, g, b].map((v) => clampByte(v).toString(16).padStart(2, '0')).join('').toUpperCase();
  }

  function rgbToHsl(r, g, b) {
    r /= 255; g /= 255; b /= 255;
    const max = Math.max(r, g, b);
    const min = Math.min(r, g, b);
    let h = 0;
    let s = 0;
    const l = (max + min) / 2;
    if (max !== min) {
      const d = max - min;
      s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
      if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
      else if (max === g) h = (b - r) / d + 2;
      else h = (r - g) / d + 4;
      h /= 6;
    }
    return [h, s, l];
  }

  function hslToRgb(h, s, l) {
    if (s === 0) {
      const v = l * 255;
      return [v, v, v];
    }
    const hue2rgb = (p, q, t) => {
      if (t < 0) t += 1;
      if (t > 1) t -= 1;
      if (t < 1 / 6) return p + (q - p) * 6 * t;
      if (t < 1 / 2) return q;
      if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
      return p;
    };
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    return [
      hue2rgb(p, q, h + 1 / 3) * 255,
      hue2rgb(p, q, h) * 255,
      hue2rgb(p, q, h - 1 / 3) * 255,
    ];
  }

  function applyThemeTint(hex, tint) {
    if (!hex || typeof hex !== 'string') return '';
    const clean = hex.replace('#', '');
    if (!/^[0-9A-Fa-f]{6}$/.test(clean)) return '';
    const t = Number(tint);
    if (!t || Number.isNaN(t)) return '#' + clean.toUpperCase();
    const r = parseInt(clean.slice(0, 2), 16);
    const g = parseInt(clean.slice(2, 4), 16);
    const b = parseInt(clean.slice(4, 6), 16);
    let [h, s, l] = rgbToHsl(r, g, b);
    if (t > 0) l = l * (1 - t) + t;
    else l = l * (1 + t);
    l = Math.max(0, Math.min(1, l));
    const [nr, ng, nb] = hslToRgb(h, s, l);
    return rgbToHex(nr, ng, nb);
  }

  function normalizeHex(raw, isFill) {
    if (!raw || typeof raw !== 'string') return '';
    const s = raw.trim().toUpperCase();
    if (/^[0-9A-F]{8}$/.test(s)) {
      if (isFill && s === '00000000') return '';
      return '#' + s.slice(2);
    }
    if (/^[0-9A-F]{6}$/.test(s)) {
      return '#' + s;
    }
    return '';
  }

  function childrenByLocalName(parent, localName) {
    if (!parent || !parent.childNodes) return [];
    const out = [];
    for (let i = 0; i < parent.childNodes.length; i++) {
      const n = parent.childNodes[i];
      if (n.nodeType === 1 && (n.localName === localName || n.nodeName.split(':').pop() === localName)) {
        out.push(n);
      }
    }
    return out;
  }

  function firstChildByLocalName(parent, localName) {
    return childrenByLocalName(parent, localName)[0] || null;
  }

  function findAllByLocalName(parent, localName) {
    if (!parent || !parent.getElementsByTagName) return [];
    const out = [];
    const all = parent.getElementsByTagName('*');
    for (let i = 0; i < all.length; i++) {
      const n = all[i];
      if (n.localName === localName || n.nodeName.split(':').pop() === localName) {
        out.push(n);
      }
    }
    return out;
  }

  function resolveOoxmlColor(colorEl, themePalette, isFill = false) {
    if (!colorEl) return '';
    const rgb = colorEl.getAttribute('rgb');
    if (rgb) {
      const hex = normalizeHex(rgb, isFill);
      if (hex) {
        const tint = colorEl.getAttribute('tint');
        return tint !== null ? applyThemeTint(hex, parseFloat(tint)) : hex;
      }
      return '';
    }
    const themeAttr = colorEl.getAttribute('theme');
    if (themeAttr !== null) {
      const idx = parseInt(themeAttr, 10);
      const base = (themePalette && themePalette[idx]) || DEFAULT_THEME_PALETTE[idx] || '';
      if (!base) return '';
      const tint = colorEl.getAttribute('tint');
      return tint !== null ? applyThemeTint(base, parseFloat(tint)) : base.toUpperCase();
    }
    const idxAttr = colorEl.getAttribute('indexed');
    if (idxAttr !== null) {
      const idx = parseInt(idxAttr, 10);
      if (idx >= 0 && idx < INDEXED_COLORS.length) {
        const tint = colorEl.getAttribute('tint');
        return tint !== null ? applyThemeTint(INDEXED_COLORS[idx], parseFloat(tint)) : INDEXED_COLORS[idx];
      }
      return '';
    }
    return '';
  }

  function borderStyleToCss(styleName, colorHex) {
    if (!styleName || styleName === 'none') return '';
    const color = colorHex || '#334155';
    const map = {
      thin: `1px solid ${color}`,
      hair: `1px solid ${color}`,
      medium: `2px solid ${color}`,
      thick: `3px solid ${color}`,
      dashed: `1px dashed ${color}`,
      mediumDashed: `2px dashed ${color}`,
      dashDot: `1px dashed ${color}`,
      dashDotDot: `1px dashed ${color}`,
      dotted: `1px dotted ${color}`,
      double: `3px double ${color}`,
      slantDashDot: `1px dashed ${color}`,
    };
    return map[styleName] || `1px solid ${color}`;
  }

  function colLettersToIdx(letters) {
    const s = String(letters || '').toUpperCase();
    let col = 0;
    for (let i = 0; i < s.length; i++) col = col * 26 + (s.charCodeAt(i) - 64);
    return col - 1;
  }

  function parseRefCell(ref) {
    const m = String(ref || '').trim().match(/^\$?([A-Za-z]{1,3})\$?(\d{1,6})$/);
    if (!m) return null;
    return { r: parseInt(m[2], 10) - 1, c: colLettersToIdx(m[1]) };
  }

  function parseRefRange(ref) {
    const parts = String(ref || '').split(':');
    if (parts.length !== 2) return null;
    const p1 = parseRefCell(parts[0]);
    const p2 = parseRefCell(parts[1]);
    if (!p1 || !p2) return null;
    return {
      r1: Math.min(p1.r, p2.r),
      c1: Math.min(p1.c, p2.c),
      r2: Math.max(p1.r, p2.r),
      c2: Math.max(p1.c, p2.c),
    };
  }

  function parseThemePalette(xmlText) {
    const palette = DEFAULT_THEME_PALETTE.slice();
    if (!xmlText || typeof DOMParser === 'undefined') return palette;
    try {
      const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
      const scheme = findAllByLocalName(doc, 'clrScheme')[0];
      if (!scheme) return palette;
      THEME_TAG_ORDER.forEach((tag, idx) => {
        const entry = firstChildByLocalName(scheme, tag);
        if (!entry) return;
        const srgb = firstChildByLocalName(entry, 'srgbClr');
        if (srgb && srgb.getAttribute('val')) {
          const hex = normalizeHex(srgb.getAttribute('val'), false);
          if (hex) { palette[idx] = hex; return; }
        }
        const sys = firstChildByLocalName(entry, 'sysClr');
        if (sys && (sys.getAttribute('lastClr') || sys.getAttribute('val'))) {
          const hex = normalizeHex(sys.getAttribute('lastClr') || sys.getAttribute('val'), false);
          if (hex) palette[idx] = hex;
        }
      });
    } catch (_) {}
    return palette;
  }

  function parseStylesXml(xmlText, themePalette) {
    const result = { numFmts: Object.assign({}, BUILTIN_NUMFMTS), cellXfs: [] };
    if (!xmlText || typeof DOMParser === 'undefined') return result;
    const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
    const rootEl = doc.documentElement;

    // 1. Custom numFmts
    const numFmtsEl = firstChildByLocalName(rootEl, 'numFmts');
    if (numFmtsEl) {
      childrenByLocalName(numFmtsEl, 'numFmt').forEach((nf) => {
        const id = parseInt(nf.getAttribute('numFmtId') || '', 10);
        const code = nf.getAttribute('formatCode') || '';
        if (!Number.isNaN(id) && code) result.numFmts[id] = code;
      });
    }

    // 2. Fonts
    const fonts = [];
    const fontsEl = firstChildByLocalName(rootEl, 'fonts');
    if (fontsEl) {
      childrenByLocalName(fontsEl, 'font').forEach((fEl) => {
        const obj = {};
        if (firstChildByLocalName(fEl, 'b')) {
          const bVal = firstChildByLocalName(fEl, 'b').getAttribute('val');
          obj.bold = bVal !== '0' && bVal !== 'false';
        }
        if (firstChildByLocalName(fEl, 'i')) {
          const iVal = firstChildByLocalName(fEl, 'i').getAttribute('val');
          obj.italic = iVal !== '0' && iVal !== 'false';
        }
        if (firstChildByLocalName(fEl, 'u')) {
          const uVal = firstChildByLocalName(fEl, 'u').getAttribute('val');
          obj.underline = uVal !== 'none';
        }
        if (firstChildByLocalName(fEl, 'strike')) {
          const sVal = firstChildByLocalName(fEl, 'strike').getAttribute('val');
          obj.strike = sVal !== '0' && sVal !== 'false';
        }
        const szEl = firstChildByLocalName(fEl, 'sz');
        if (szEl && szEl.getAttribute('val')) {
          const pt = parseFloat(szEl.getAttribute('val'));
          if (!Number.isNaN(pt) && pt > 0) obj.fontSize = `${Math.max(8, Math.min(48, pt))}pt`;
        }
        const nameEl = firstChildByLocalName(fEl, 'name');
        if (nameEl && nameEl.getAttribute('val')) obj.font = nameEl.getAttribute('val');
        const colEl = firstChildByLocalName(fEl, 'color');
        const col = resolveOoxmlColor(colEl, themePalette, false);
        if (col) obj.color = col;
        fonts.push(obj);
      });
    }

    // 3. Fills (only patternType="solid")
    const fills = [];
    const fillsEl = firstChildByLocalName(rootEl, 'fills');
    if (fillsEl) {
      childrenByLocalName(fillsEl, 'fill').forEach((fl) => {
        const pf = firstChildByLocalName(fl, 'patternFill');
        if (!pf) { fills.push({}); return; }
        const pType = (pf.getAttribute('patternType') || '').toLowerCase();
        if (pType !== 'solid') { fills.push({}); return; }
        const fg = resolveOoxmlColor(firstChildByLocalName(pf, 'fgColor'), themePalette, true);
        const bg = !fg ? resolveOoxmlColor(firstChildByLocalName(pf, 'bgColor'), themePalette, true) : '';
        fills.push(fg || bg ? { bg: fg || bg } : {});
      });
    }

    // 4. Borders
    const borders = [];
    const bordersEl = firstChildByLocalName(rootEl, 'borders');
    if (bordersEl) {
      childrenByLocalName(bordersEl, 'border').forEach((bEl) => {
        const sides = {};
        ['top', 'right', 'bottom', 'left'].forEach((side) => {
          const sEl = firstChildByLocalName(bEl, side);
          if (!sEl) return;
          const st = sEl.getAttribute('style') || '';
          if (!st || st === 'none') return;
          const col = resolveOoxmlColor(firstChildByLocalName(sEl, 'color'), themePalette, false);
          const css = borderStyleToCss(st, col);
          if (css) sides[side] = css;
        });
        borders.push(Object.keys(sides).length ? sides : null);
      });
    }

    // 5. cellXfs
    const xfsEl = firstChildByLocalName(rootEl, 'cellXfs');
    if (xfsEl) {
      childrenByLocalName(xfsEl, 'xf').forEach((xf) => {
        const style = {};
        const nfId = parseInt(xf.getAttribute('numFmtId') || '0', 10);
        if (!Number.isNaN(nfId) && nfId > 0) {
          style.numFmtId = nfId;
          if (result.numFmts[nfId]) style.numFmtCode = result.numFmts[nfId];
        }
        const fId = parseInt(xf.getAttribute('fontId') || '0', 10);
        if (fonts[fId]) Object.assign(style, fonts[fId]);
        const flId = parseInt(xf.getAttribute('fillId') || '0', 10);
        if (fills[flId]?.bg) style.bg = fills[flId].bg;
        const bId = parseInt(xf.getAttribute('borderId') || '0', 10);
        if (borders[bId]) style.borders = borders[bId];

        const alEl = firstChildByLocalName(xf, 'alignment');
        if (alEl) {
          const h = (alEl.getAttribute('horizontal') || '').toLowerCase();
          if (h === 'center' || h === 'centercontinuous') style.align = 'center';
          else if (h === 'right') style.align = 'right';
          else if (h === 'left') style.align = 'left';

          const v = (alEl.getAttribute('vertical') || '').toLowerCase();
          if (v === 'top') style.vAlign = 'top';
          else if (v === 'bottom') style.vAlign = 'bottom';
          else if (v === 'center') style.vAlign = 'middle';

          const wt = alEl.getAttribute('wrapText');
          if (wt === '1' || wt === 'true') style.wrapText = true;
        }
        result.cellXfs.push(style);
      });
    }
    return result;
  }

  function hasMeaningfulStyle(st) {
    if (!st) return false;
    return Boolean(
      st.bg || st.color || st.bold || st.italic || st.underline || st.strike ||
      st.borders || st.align || st.vAlign || st.wrapText || st.font || st.fontSize ||
      (typeof st.numFmtId === 'number' && st.numFmtId > 0) || st.numFmtCode
    );
  }

  function normalizeZipPath(target) {
    let p = String(target || '').replace(/^\/+/, '');
    if (!p.startsWith('xl/')) p = `xl/${p.replace(/^\.\//, '')}`;
    return p;
  }

  async function extractStylesFromXlsx(arrayBuffer) {
    if (typeof JSZip === 'undefined' || typeof DOMParser === 'undefined') return null;
    try {
      const zip = await JSZip.loadAsync(arrayBuffer);
      const readText = async (path) => {
        const f = zip.file(path);
        return f ? f.async('text') : '';
      };

      const themeXml = await readText('xl/theme/theme1.xml');
      const themePalette = parseThemePalette(themeXml);
      const stylesXml = await readText('xl/styles.xml');
      const parsedStyles = parseStylesXml(stylesXml, themePalette);

      const wbXml = await readText('xl/workbook.xml');
      const relsXml = await readText('xl/_rels/workbook.xml.rels');
      const relMap = {};
      if (relsXml) {
        const relDoc = new DOMParser().parseFromString(relsXml, 'application/xml');
        findAllByLocalName(relDoc, 'Relationship').forEach((el) => {
          const id = el.getAttribute('Id');
          const target = el.getAttribute('Target');
          if (id && target) relMap[id] = normalizeZipPath(target);
        });
      }

      const sheetMetaMap = {};
      if (wbXml) {
        const wbDoc = new DOMParser().parseFromString(wbXml, 'application/xml');
        const sheetEls = findAllByLocalName(wbDoc, 'sheet');
        for (let i = 0; i < sheetEls.length; i++) {
          const shEl = sheetEls[i];
          const name = shEl.getAttribute('name') || `Sheet${i + 1}`;
          const rId = shEl.getAttribute('r:id') || shEl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || '';
          const xmlPath = relMap[rId] || `xl/worksheets/sheet${i + 1}.xml`;
          const wsXml = await readText(xmlPath);
          if (!wsXml) continue;

          const wsDoc = new DOMParser().parseFromString(wsXml, 'application/xml');
          const merges = [];
          findAllByLocalName(wsDoc, 'mergeCell').forEach((mc) => {
            const rng = parseRefRange(mc.getAttribute('ref'));
            if (rng && (rng.r2 > rng.r1 || rng.c2 > rng.c1)) merges.push(rng);
          });

          const colWidths = {};
          findAllByLocalName(wsDoc, 'col').forEach((colEl) => {
            const min = parseInt(colEl.getAttribute('min') || '0', 10);
            const max = parseInt(colEl.getAttribute('max') || '0', 10);
            const w = parseFloat(colEl.getAttribute('width') || '0');
            if (min >= 1 && max >= min && w > 0) {
              const px = Math.max(48, Math.min(420, Math.round(w * 7.6 + 12)));
              for (let c = min - 1; c < Math.min(max, 80); c++) colWidths[c] = px;
            }
          });

          const rowHeights = {};
          const cellStyles = {};
          let maxRow = 0;
          let maxCol = 0;
          findAllByLocalName(wsDoc, 'row').forEach((rowEl) => {
            const r1 = parseInt(rowEl.getAttribute('r') || '0', 10);
            const r = r1 > 0 ? r1 - 1 : -1;
            const ht = parseFloat(rowEl.getAttribute('ht') || '0');
            if (r >= 0 && ht > 0) {
              rowHeights[r] = Math.max(22, Math.min(260, Math.round(ht * 1.35)));
              if (r > maxRow) maxRow = r;
            }
            childrenByLocalName(rowEl, 'c').forEach((cEl) => {
              const ref = cEl.getAttribute('r');
              const sAttr = cEl.getAttribute('s');
              if (!ref || sAttr === null) return;
              const coord = parseRefCell(ref);
              if (!coord) return;
              const xf = parsedStyles.cellXfs[parseInt(sAttr, 10)];
              if (hasMeaningfulStyle(xf)) {
                cellStyles[`${coord.r},${coord.c}`] = JSON.parse(JSON.stringify(xf));
                if (coord.r > maxRow) maxRow = coord.r;
                if (coord.c > maxCol) maxCol = coord.c;
              }
            });
          });

          sheetMetaMap[name] = { merges, colWidths, rowHeights, cellStyles, maxRow, maxCol };
        }
      }
      return { themePalette, sheetMetaMap };
    } catch (err) {
      console.warn('[XlsxStyleEngine] parse failed:', err);
      return null;
    }
  }

  /* ==================== NUMBER & DATE FORMATTER ==================== */
  function stripFormatQuotesAndSections(code) {
    if (!code) return '';
    // First section applies to positive numbers
    const first = String(code).split(';')[0];
    return first.replace(/\[[^\]]*\]/g, '').replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/_/g, '');
  }

  function isDateNumFmt(numFmtId, numFmtCode) {
    if (typeof numFmtId === 'number' && DATE_BUILTIN_IDS.has(numFmtId)) return true;
    if (!numFmtCode || numFmtCode === 'General' || numFmtCode === '@') return false;
    const cleaned = stripFormatQuotesAndSections(numFmtCode).toLowerCase();
    return /[ymdhs]/.test(cleaned) && !cleaned.includes('0');
  }

  function excelSerialToDateString(serial, fmtCode) {
    const num = Number(serial);
    if (!Number.isFinite(num) || num < 0) return String(serial);
    const ms = Math.round(Date.UTC(1899, 11, 30) + num * 86400000);
    const d = new Date(ms);
    if (Number.isNaN(d.getTime())) return String(serial);
    const Y = String(d.getUTCFullYear());
    const M = String(d.getUTCMonth() + 1).padStart(2, '0');
    const D = String(d.getUTCDate()).padStart(2, '0');
    const h = String(d.getUTCHours()).padStart(2, '0');
    const m = String(d.getUTCMinutes()).padStart(2, '0');
    const c = String(fmtCode || '').toLowerCase();
    const hasTime = /h/.test(stripFormatQuotesAndSections(c));
    if (c.includes('/')) {
      if (!/y/.test(c)) return `${M}/${D}`;
      return hasTime ? `${Y}/${M}/${D} ${h}:${m}` : `${Y}/${M}/${D}`;
    }
    return hasTime ? `${Y}-${M}-${D} ${h}:${m}` : `${Y}-${M}-${D}`;
  }

  function detectCurrencySymbol(code) {
    if (!code) return '';
    const bracket = String(code).match(/\[\$([^\]-]+)(?:-[^\]]+)?\]/);
    if (bracket && bracket[1]) return bracket[1];
    if (code.includes('₩')) return '₩';
    if (code.includes('$')) return '$';
    if (code.includes('€')) return '€';
    if (code.includes('¥')) return '¥';
    if (code.includes('£')) return '£';
    return '';
  }

  function formatValueWithNumFmt(val, numFmtCode, numFmtId) {
    if (val === '' || val === null || val === undefined) return '';
    if (typeof val !== 'number') return String(val);
    const effectiveCode = numFmtCode || (typeof numFmtId === 'number' ? BUILTIN_NUMFMTS[numFmtId] : '') || 'General';
    if (effectiveCode === 'General' || effectiveCode === '@') {
      return val.toLocaleString('ko-KR');
    }
    if (isDateNumFmt(numFmtId, effectiveCode)) {
      return excelSerialToDateString(val, effectiveCode);
    }

    const positiveSec = String(effectiveCode).split(';')[0];
    const decMatch = positiveSec.match(/\.([0#]+)/);
    const decimals = decMatch ? decMatch[1].length : 0;
    const useComma = positiveSec.includes(',');
    const isNeg = val < 0;
    const absVal = Math.abs(val);

    if (positiveSec.includes('%')) {
      const pct = (absVal * 100).toLocaleString('ko-KR', {
        minimumFractionDigits: decimals,
        maximumFractionDigits: decimals,
        useGrouping: useComma,
      });
      return `${isNeg ? '-' : ''}${pct}%`;
    }

    const sym = detectCurrencySymbol(positiveSec);
    const formatted = absVal.toLocaleString('ko-KR', {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
      useGrouping: useComma,
    });
    if (sym) {
      return `${isNeg ? '-' : ''}${sym}${formatted}`;
    }
    return `${isNeg ? '-' : ''}${formatted}`;
  }

  const XlsxStyleEngine = {
    extractStylesFromXlsx,
    formatValueWithNumFmt,
    isDateNumFmt,
    applyThemeTint,
    excelSerialToDateString,
    parseThemePalette,
    parseStylesXml,
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = { XlsxStyleEngine };
  }
  root.XlsxStyleEngine = XlsxStyleEngine;
})(typeof globalThis !== 'undefined' ? globalThis : window);
