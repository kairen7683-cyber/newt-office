/* NewtOffice AI — Full-Fidelity Client-Side .docx OOXML Style Renderer (v15)
 * Uses JSZip (already loaded) + DOMParser to convert .docx into inline-styled,
 * contenteditable-friendly, XSS-safe HTML with responsive mobile table wrappers.
 */
(function (root) {
  'use strict';

  const HIGHLIGHT_MAP = {
    yellow: '#FFFF00',
    green: '#00FF00',
    cyan: '#00FFFF',
    magenta: '#FF00FF',
    blue: '#0000FF',
    red: '#FF0000',
    darkBlue: '#000080',
    darkCyan: '#008080',
    darkGreen: '#008000',
    darkMagenta: '#800080',
    darkRed: '#800000',
    darkYellow: '#808000',
    darkGray: '#808080',
    lightGray: '#C0C0C0',
    black: '#000000',
    white: '#FFFFFF',
  };

  const THEME_ALIASES = {
    text1: 'dk1',
    background1: 'lt1',
    text2: 'dk2',
    background2: 'lt2',
    hyperlink: 'hlink',
    followedHyperlink: 'folHlink',
    tx1: 'dk1',
    bg1: 'lt1',
    tx2: 'dk2',
    bg2: 'lt2',
  };

  const DEFAULT_THEME_COLORS = {
    dk1: '000000',
    lt1: 'FFFFFF',
    dk2: '1F497D',
    lt2: 'EEECE1',
    accent1: '4F81BD',
    accent2: 'C0504D',
    accent3: '9BBB59',
    accent4: '8064A2',
    accent5: '4BACC6',
    accent6: 'F79646',
    hlink: '0000FF',
    folHlink: '800080',
  };

  const MIME_BY_EXT = {
    png: 'image/png',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    gif: 'image/gif',
    webp: 'image/webp',
    bmp: 'image/bmp',
    svg: 'image/svg+xml',
    tif: 'image/tiff',
    tiff: 'image/tiff',
  };

  /* ==================== XML & SAFETY HELPERS ==================== */
  function localName(el) {
    if (!el || el.nodeType !== 1) return '';
    if (el.localName) return el.localName;
    const n = el.nodeName || '';
    const idx = n.indexOf(':');
    return idx >= 0 ? n.slice(idx + 1) : n;
  }

  function directChildren(el, name) {
    if (!el || !el.childNodes) return [];
    const out = [];
    for (let i = 0; i < el.childNodes.length; i++) {
      const ch = el.childNodes[i];
      if (ch.nodeType === 1 && (!name || localName(ch) === name)) {
        out.push(ch);
      }
    }
    return out;
  }

  function firstChild(el, name) {
    if (!el || !el.childNodes) return null;
    for (let i = 0; i < el.childNodes.length; i++) {
      const ch = el.childNodes[i];
      if (ch.nodeType === 1 && localName(ch) === name) return ch;
    }
    return null;
  }

  function firstDescendant(el, name) {
    if (!el || !el.getElementsByTagName) return null;
    const all = el.getElementsByTagName('*');
    for (let i = 0; i < all.length; i++) {
      if (localName(all[i]) === name) return all[i];
    }
    return null;
  }

  function descendants(el, name) {
    const out = [];
    if (!el || !el.getElementsByTagName) return out;
    const all = el.getElementsByTagName('*');
    for (let i = 0; i < all.length; i++) {
      if (localName(all[i]) === name) out.push(all[i]);
    }
    return out;
  }

  function attr(el, name) {
    if (!el || !el.attributes) return null;
    for (let i = 0; i < el.attributes.length; i++) {
      const a = el.attributes[i];
      const aLocal = a.localName || (a.name.includes(':') ? a.name.split(':').pop() : a.name);
      if (aLocal === name || a.name === name) return a.value;
    }
    return null;
  }

  function parseXml(xmlText) {
    if (!xmlText || typeof DOMParser === 'undefined') return null;
    const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
    if (!doc) return null;
    const err = doc.getElementsByTagName('parsererror');
    if (err && err.length > 0) return null;
    return doc.documentElement;
  }

  function escapeHtml(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function preserveSpaces(text, xmlSpacePreserve) {
    const escaped = escapeHtml(text);
    if (!escaped) return '';
    let out = escaped.replace(/ {2,}/g, (m) => '&nbsp;'.repeat(m.length));
    if (xmlSpacePreserve) {
      if (out.startsWith(' ')) out = '&nbsp;' + out.slice(1);
      if (out.endsWith(' ')) out = out.slice(0, -1) + '&nbsp;';
    }
    return out;
  }

  function sanitizeUrl(url) {
    const s = String(url || '').trim();
    if (!s) return '';
    if (s.startsWith('#')) return s;
    try {
      const lower = s.toLowerCase();
      if (lower.startsWith('http://') || lower.startsWith('https://') || lower.startsWith('mailto:')) {
        return s;
      }
      return '';
    } catch {
      return '';
    }
  }

  function sanitizeFontName(name) {
    return String(name || '')
      .replace(/["'<>\\;{}]/g, '')
      .trim();
  }

  function isToggleOn(el) {
    if (!el) return null;
    const v = attr(el, 'val');
    if (v === null || v === '') return true;
    const low = v.toLowerCase();
    if (low === '0' || low === 'false' || low === 'off' || low === 'none') return false;
    return true;
  }

  function twipsToPt(twips) {
    const n = Number(twips);
    if (!Number.isFinite(n)) return null;
    return +(n / 20).toFixed(2);
  }

  function twipsToPx(twips) {
    const n = Number(twips);
    if (!Number.isFinite(n)) return null;
    return +(n / 15).toFixed(1);
  }

  function styleObjToString(obj) {
    const parts = [];
    for (const key of Object.keys(obj)) {
      const val = obj[key];
      if (val !== null && val !== undefined && val !== '') {
        parts.push(`${key}:${val}`);
      }
    }
    return parts.join(';');
  }

  /* ==================== THEME & COLOR HELPERS ==================== */
  function isValidHex6(v) {
    return typeof v === 'string' && /^[0-9a-fA-F]{6}$/.test(v);
  }

  function applyTintShade(hex6, tintHex, shadeHex) {
    if (!isValidHex6(hex6)) return null;
    let r = parseInt(hex6.slice(0, 2), 16);
    let g = parseInt(hex6.slice(2, 4), 16);
    let b = parseInt(hex6.slice(4, 6), 16);

    if (tintHex && /^[0-9a-fA-F]{1,2}$/.test(tintHex)) {
      const tint = parseInt(tintHex, 16) / 255;
      r = Math.round(r + (255 - r) * (1 - tint));
      g = Math.round(g + (255 - g) * (1 - tint));
      b = Math.round(b + (255 - b) * (1 - tint));
    }
    if (shadeHex && /^[0-9a-fA-F]{1,2}$/.test(shadeHex)) {
      const shade = parseInt(shadeHex, 16) / 255;
      r = Math.round(r * shade);
      g = Math.round(g * shade);
      b = Math.round(b * shade);
    }

    const clamp = (x) => Math.max(0, Math.min(255, x)).toString(16).padStart(2, '0').toUpperCase();
    return `#${clamp(r)}${clamp(g)}${clamp(b)}`;
  }

  function parseThemeColors(themeRoot) {
    const colors = Object.assign({}, DEFAULT_THEME_COLORS);
    if (!themeRoot) return colors;
    const clrScheme = firstDescendant(themeRoot, 'clrScheme');
    if (!clrScheme) return colors;
    directChildren(clrScheme).forEach((entry) => {
      const name = localName(entry);
      const srgb = firstChild(entry, 'srgbClr');
      const sys = firstChild(entry, 'sysClr');
      const val = srgb ? attr(srgb, 'val') : sys ? attr(sys, 'lastClr') || attr(sys, 'val') : null;
      if (val && isValidHex6(val)) {
        colors[name] = val.toUpperCase();
      }
    });
    return colors;
  }

  function resolveColorAttr(el, valAttr, themeAttr, tintAttr, shadeAttr, themeColors) {
    if (!el) return null;
    const rawVal = attr(el, valAttr);
    const themeName = attr(el, themeAttr);
    const tint = attr(el, tintAttr);
    const shade = attr(el, shadeAttr);
    const low = (rawVal || '').toLowerCase();

    if (themeName && themeName.toLowerCase() !== 'none') {
      const key = THEME_ALIASES[themeName] || themeName;
      const base = (themeColors && themeColors[key]) || DEFAULT_THEME_COLORS[key];
      if (base) return applyTintShade(base, tint, shade);
    }
    if (!rawVal || low === 'auto' || low === 'none' || low === 'nil' || low === 'clear') {
      return null;
    }
    if (isValidHex6(rawVal)) {
      return `#${rawVal.toUpperCase()}`;
    }
    if (/^[0-9a-fA-F]{3}$/.test(rawVal)) {
      const exp = rawVal.split('').map((c) => c + c).join('').toUpperCase();
      return `#${exp}`;
    }
    return null;
  }

  function resolveShadingFill(shdEl, themeColors) {
    if (!shdEl) return null;
    const shdVal = (attr(shdEl, 'val') || '').toLowerCase();
    if (shdVal === 'nil') return null;
    const fill = resolveColorAttr(shdEl, 'fill', 'themeFill', 'themeFillTint', 'themeFillShade', themeColors);
    if (fill) return fill;
    // Some Word docs encode solid shading via val="solid" + color
    if (shdVal === 'solid') {
      return resolveColorAttr(shdEl, 'color', 'themeColor', 'themeTint', 'themeShade', themeColors);
    }
    return null;
  }

  function parseBorderCss(bdrEl, themeColors) {
    if (!bdrEl) return null;
    const val = (attr(bdrEl, 'val') || 'single').toLowerCase();
    if (val === 'none' || val === 'nil') {
      return { isNone: true, css: 'none', spacePt: 0 };
    }
    const szRaw = Number(attr(bdrEl, 'sz'));
    // OOXML sz is in eighths of a point; 1pt = 1.333px
    let widthPx = Number.isFinite(szRaw) && szRaw > 0 ? Math.max(0.75, +((szRaw / 8) * 1.333).toFixed(1)) : 1;
    let cssStyle = 'solid';
    if (val === 'double') {
      cssStyle = 'double';
      widthPx = Math.max(3, widthPx * 2);
    } else if (val === 'dashed' || val === 'dashsmallgap' || val === 'dashdotstroked') {
      cssStyle = 'dashed';
    } else if (val === 'dotted') {
      cssStyle = 'dotted';
    } else if (val === 'thick') {
      widthPx = Math.max(2.5, widthPx);
    } else if (val === 'thinthicksmallgap' || val === 'thickthinsmallgap') {
      cssStyle = 'double';
      widthPx = Math.max(3, widthPx);
    }
    const color = resolveColorAttr(bdrEl, 'color', 'themeColor', 'themeTint', 'themeShade', themeColors) || '#1F2937';
    const spaceRaw = Number(attr(bdrEl, 'space'));
    const spacePt = Number.isFinite(spaceRaw) && spaceRaw > 0 ? Math.min(spaceRaw, 18) : 0;
    return {
      isNone: false,
      css: `${widthPx}px ${cssStyle} ${color}`,
      spacePt,
      color,
      widthPx,
    };
  }

  function parseBorderSet(bdrContainer, themeColors) {
    const out = {};
    if (!bdrContainer) return out;
    ['top', 'bottom', 'left', 'right', 'start', 'end', 'insideH', 'insideV'].forEach((side) => {
      const el = firstChild(bdrContainer, side);
      if (!el) return;
      const mapped = side === 'start' ? 'left' : side === 'end' ? 'right' : side;
      out[mapped] = parseBorderCss(el, themeColors);
    });
    return out;
  }

  /* ==================== PROPERTY PARSERS ==================== */
  function parseRunProps(rPrEl, themeColors) {
    const props = {};
    if (!rPrEl) return props;
    const rStyle = firstChild(rPrEl, 'rStyle');
    if (rStyle) props.rStyle = attr(rStyle, 'val');

    const b = firstChild(rPrEl, 'b');
    if (b) props.bold = isToggleOn(b);
    const i = firstChild(rPrEl, 'i');
    if (i) props.italic = isToggleOn(i);
    const strike = firstChild(rPrEl, 'strike');
    const dstrike = firstChild(rPrEl, 'dstrike');
    if (strike) props.strike = isToggleOn(strike);
    else if (dstrike) props.strike = isToggleOn(dstrike);

    const u = firstChild(rPrEl, 'u');
    if (u) {
      const uv = (attr(u, 'val') || 'single').toLowerCase();
      props.underline = uv !== 'none' && uv !== '0' && uv !== 'false';
    }

    const sz = firstChild(rPrEl, 'sz');
    const szCs = firstChild(rPrEl, 'szCs');
    const szVal = sz ? Number(attr(sz, 'val')) : szCs ? Number(attr(szCs, 'val')) : NaN;
    if (Number.isFinite(szVal) && szVal > 0) {
      props.fontSizePt = +(szVal / 2).toFixed(1);
    }

    const colorEl = firstChild(rPrEl, 'color');
    if (colorEl) {
      const c = resolveColorAttr(colorEl, 'val', 'themeColor', 'themeTint', 'themeShade', themeColors);
      if (c) props.color = c;
    }

    const hlEl = firstChild(rPrEl, 'highlight');
    if (hlEl) {
      const hv = attr(hlEl, 'val');
      if (hv && hv.toLowerCase() !== 'none' && HIGHLIGHT_MAP[hv]) {
        props.highlight = HIGHLIGHT_MAP[hv];
      }
    }

    const shdEl = firstChild(rPrEl, 'shd');
    if (shdEl) {
      const fill = resolveShadingFill(shdEl, themeColors);
      if (fill) props.bg = fill;
    }

    const vaEl = firstChild(rPrEl, 'vertAlign');
    if (vaEl) {
      const vav = (attr(vaEl, 'val') || '').toLowerCase();
      if (vav === 'superscript' || vav === 'subscript') props.vertAlign = vav;
    }

    const rFonts = firstChild(rPrEl, 'rFonts');
    if (rFonts) {
      const font =
        sanitizeFontName(attr(rFonts, 'eastAsia')) ||
        sanitizeFontName(attr(rFonts, 'ascii')) ||
        sanitizeFontName(attr(rFonts, 'hAnsi'));
      if (font) props.fontFamily = font;
    }
    return props;
  }

  function parseParaProps(pPrEl, themeColors) {
    const props = {};
    if (!pPrEl) return props;
    const pStyle = firstChild(pPrEl, 'pStyle');
    if (pStyle) props.pStyle = attr(pStyle, 'val');

    const jc = firstChild(pPrEl, 'jc');
    if (jc) {
      const v = (attr(jc, 'val') || '').toLowerCase();
      if (v === 'center') props.align = 'center';
      else if (v === 'right' || v === 'end') props.align = 'right';
      else if (v === 'both' || v === 'distribute') props.align = 'justify';
      else if (v === 'left' || v === 'start') props.align = 'left';
    }

    const sp = firstChild(pPrEl, 'spacing');
    if (sp) {
      const before = attr(sp, 'before');
      const after = attr(sp, 'after');
      const line = attr(sp, 'line');
      const lineRule = (attr(sp, 'lineRule') || 'auto').toLowerCase();
      if (before !== null && before !== '') props.spaceBeforePt = twipsToPt(before);
      if (after !== null && after !== '') props.spaceAfterPt = twipsToPt(after);
      if (line !== null && line !== '') {
        const ln = Number(line);
        if (Number.isFinite(ln) && ln > 0) {
          if (lineRule === 'auto') {
            props.lineHeight = Math.max(1.05, Math.min(2.6, +(ln / 240).toFixed(2)));
          } else {
            props.lineHeightPt = Math.max(8, twipsToPt(ln));
          }
        }
      }
    }

    const ind = firstChild(pPrEl, 'ind');
    if (ind) {
      const left = attr(ind, 'left') ?? attr(ind, 'start');
      const right = attr(ind, 'right') ?? attr(ind, 'end');
      const firstLine = attr(ind, 'firstLine');
      const hanging = attr(ind, 'hanging');
      if (left !== null && left !== '') props.indLeftPt = twipsToPt(left);
      if (right !== null && right !== '') props.indRightPt = twipsToPt(right);
      if (firstLine !== null && firstLine !== '') props.indFirstLinePt = twipsToPt(firstLine);
      if (hanging !== null && hanging !== '') props.indHangingPt = twipsToPt(hanging);
    }

    const shd = firstChild(pPrEl, 'shd');
    if (shd) {
      const fill = resolveShadingFill(shd, themeColors);
      if (fill) props.bg = fill;
    }

    const pBdr = firstChild(pPrEl, 'pBdr');
    if (pBdr) {
      props.borders = parseBorderSet(pBdr, themeColors);
    }

    const numPr = firstChild(pPrEl, 'numPr');
    if (numPr) {
      const ilvl = firstChild(numPr, 'ilvl');
      const numId = firstChild(numPr, 'numId');
      if (numId) {
        props.numId = attr(numId, 'val');
        props.ilvl = ilvl ? Math.max(0, parseInt(attr(ilvl, 'val'), 10) || 0) : 0;
      }
    }

    const outlineLvl = firstChild(pPrEl, 'outlineLvl');
    if (outlineLvl) {
      const ov = parseInt(attr(outlineLvl, 'val'), 10);
      if (Number.isFinite(ov) && ov >= 0 && ov <= 2) props.outlineLvl = ov;
    }
    return props;
  }

  function parseMargins(marEl) {
    if (!marEl) return null;
    const out = {};
    ['top', 'bottom', 'left', 'right', 'start', 'end'].forEach((side) => {
      const el = firstChild(marEl, side);
      if (!el) return;
      const w = Number(attr(el, 'w'));
      const type = (attr(el, 'type') || 'dxa').toLowerCase();
      if (Number.isFinite(w) && type === 'dxa') {
        const mapped = side === 'start' ? 'left' : side === 'end' ? 'right' : side;
        out[mapped] = Math.max(0, Math.min(36, Math.round(twipsToPx(w))));
      }
    });
    return Object.keys(out).length ? out : null;
  }

  function parseTblProps(tblPrEl, themeColors) {
    const props = {};
    if (!tblPrEl) return props;
    const tblStyle = firstChild(tblPrEl, 'tblStyle');
    if (tblStyle) props.tblStyle = attr(tblStyle, 'val');

    const tblBorders = firstChild(tblPrEl, 'tblBorders');
    if (tblBorders) props.borders = parseBorderSet(tblBorders, themeColors);

    const shd = firstChild(tblPrEl, 'shd');
    if (shd) {
      const fill = resolveShadingFill(shd, themeColors);
      if (fill) props.bg = fill;
    }

    const mar = firstChild(tblPrEl, 'tblCellMar');
    if (mar) {
      const parsed = parseMargins(mar);
      if (parsed) props.cellMar = parsed;
    }

    const jc = firstChild(tblPrEl, 'jc');
    if (jc) props.align = (attr(jc, 'val') || '').toLowerCase();

    const tblLook = firstChild(tblPrEl, 'tblLook');
    if (tblLook) {
      const valHex = attr(tblLook, 'val');
      const bits = valHex ? parseInt(valHex, 16) : 0;
      const readFlag = (name, bitMask, fallback) => {
        const a = attr(tblLook, name);
        if (a !== null && a !== '') return a === '1' || a.toLowerCase() === 'true';
        if (valHex) return (bits & bitMask) !== 0;
        return fallback;
      };
      props.tblLook = {
        firstRow: readFlag('firstRow', 0x0020, true),
        lastRow: readFlag('lastRow', 0x0040, false),
        firstCol: readFlag('firstColumn', 0x0080, false),
        lastCol: readFlag('lastColumn', 0x0100, false),
        noHBand: readFlag('noHBand', 0x0200, false),
        noVBand: readFlag('noVBand', 0x0400, true),
      };
    }

    return props;
  }

  function parseTcProps(tcPrEl, themeColors) {
    const props = {};
    if (!tcPrEl) return props;
    const gridSpan = firstChild(tcPrEl, 'gridSpan');
    if (gridSpan) {
      const n = parseInt(attr(gridSpan, 'val'), 10);
      if (Number.isFinite(n) && n > 1) props.gridSpan = n;
    }
    const vMerge = firstChild(tcPrEl, 'vMerge');
    if (vMerge) {
      const v = (attr(vMerge, 'val') || '').toLowerCase();
      props.vMerge = v === 'restart' ? 'restart' : 'continue';
    }
    const tcW = firstChild(tcPrEl, 'tcW');
    if (tcW) {
      const w = Number(attr(tcW, 'w'));
      const type = (attr(tcW, 'type') || 'dxa').toLowerCase();
      if (Number.isFinite(w) && w > 0) props.tcW = { w, type };
    }
    const shd = firstChild(tcPrEl, 'shd');
    if (shd) {
      const fill = resolveShadingFill(shd, themeColors);
      if (fill) props.bg = fill;
    }
    const tcBorders = firstChild(tcPrEl, 'tcBorders');
    if (tcBorders) {
      props.borders = parseBorderSet(tcBorders, themeColors);
    }
    const tcMar = firstChild(tcPrEl, 'tcMar');
    if (tcMar) {
      const parsed = parseMargins(tcMar);
      if (parsed) props.cellMar = parsed;
    }
    const vAlign = firstChild(tcPrEl, 'vAlign');
    if (vAlign) {
      const v = (attr(vAlign, 'val') || '').toLowerCase();
      if (v === 'center') props.vAlign = 'middle';
      else if (v === 'bottom') props.vAlign = 'bottom';
      else props.vAlign = 'top';
    }
    return props;
  }

  function mergeProps(base, over) {
    const out = Object.assign({}, base || {});
    if (!over) return out;
    for (const k of Object.keys(over)) {
      if (k === 'borders' || k === 'cellMar' || k === 'tblLook') {
        out[k] = Object.assign({}, base && base[k], over[k]);
      } else if (over[k] !== undefined && over[k] !== null) {
        out[k] = over[k];
      }
    }
    return out;
  }

  /* ==================== STYLES.XML ENGINE ==================== */
  function parseStyles(stylesRoot, themeColors) {
    const result = {
      docDefaults: { pPr: {}, rPr: {} },
      styles: {},
      defaultParaStyleId: null,
      defaultTableStyleId: null,
    };
    if (!stylesRoot) return result;

    const docDefaults = firstChild(stylesRoot, 'docDefaults');
    if (docDefaults) {
      const rPrDef = firstChild(docDefaults, 'rPrDefault');
      const pPrDef = firstChild(docDefaults, 'pPrDefault');
      if (rPrDef) result.docDefaults.rPr = parseRunProps(firstChild(rPrDef, 'rPr'), themeColors);
      if (pPrDef) result.docDefaults.pPr = parseParaProps(firstChild(pPrDef, 'pPr'), themeColors);
    }

    directChildren(stylesRoot, 'style').forEach((stEl) => {
      const id = attr(stEl, 'styleId');
      if (!id) return;
      const type = (attr(stEl, 'type') || 'paragraph').toLowerCase();
      const isDefault = attr(stEl, 'default') === '1' || (attr(stEl, 'default') || '').toLowerCase() === 'true';
      const basedOnEl = firstChild(stEl, 'basedOn');
      const nameEl = firstChild(stEl, 'name');

      const entry = {
        id,
        type,
        name: nameEl ? attr(nameEl, 'val') || '' : '',
        basedOn: basedOnEl ? attr(basedOnEl, 'val') : null,
        pPr: parseParaProps(firstChild(stEl, 'pPr'), themeColors),
        rPr: parseRunProps(firstChild(stEl, 'rPr'), themeColors),
        tblPr: parseTblProps(firstChild(stEl, 'tblPr'), themeColors),
        tcPr: parseTcProps(firstChild(stEl, 'tcPr'), themeColors),
        tblStylePr: {},
      };

      directChildren(stEl, 'tblStylePr').forEach((tsp) => {
        const t = attr(tsp, 'type');
        if (!t) return;
        entry.tblStylePr[t] = {
          pPr: parseParaProps(firstChild(tsp, 'pPr'), themeColors),
          rPr: parseRunProps(firstChild(tsp, 'rPr'), themeColors),
          tblPr: parseTblProps(firstChild(tsp, 'tblPr'), themeColors),
          tcPr: parseTcProps(firstChild(tsp, 'tcPr'), themeColors),
        };
      });

      result.styles[id] = entry;
      if (isDefault && type === 'paragraph') result.defaultParaStyleId = id;
      if (isDefault && type === 'table') result.defaultTableStyleId = id;
    });

    return result;
  }

  function resolveStyleChain(stylesDb, styleId) {
    const chain = [];
    const seen = new Set();
    let cur = styleId;
    while (cur && !seen.has(cur) && stylesDb.styles[cur]) {
      seen.add(cur);
      chain.unshift(stylesDb.styles[cur]);
      cur = stylesDb.styles[cur].basedOn;
    }
    return chain;
  }

  function resolveParaStyle(stylesDb, styleId) {
    const id = styleId || stylesDb.defaultParaStyleId;
    let pPr = mergeProps({}, stylesDb.docDefaults.pPr);
    let rPr = mergeProps({}, stylesDb.docDefaults.rPr);
    let styleName = '';
    resolveStyleChain(stylesDb, id).forEach((s) => {
      pPr = mergeProps(pPr, s.pPr);
      rPr = mergeProps(rPr, s.rPr);
      if (s.name) styleName = s.name;
    });
    return { pPr, rPr, styleName };
  }

  function resolveCharStyle(stylesDb, styleId) {
    let rPr = {};
    resolveStyleChain(stylesDb, styleId).forEach((s) => {
      rPr = mergeProps(rPr, s.rPr);
    });
    return rPr;
  }

  function resolveTableStyle(stylesDb, styleId) {
    let tblPr = {};
    let tcPr = {};
    let pPr = {};
    let rPr = {};
    const tblStylePr = {};
    const chain = resolveStyleChain(stylesDb, styleId);
    chain.forEach((s) => {
      tblPr = mergeProps(tblPr, s.tblPr);
      tcPr = mergeProps(tcPr, s.tcPr);
      pPr = mergeProps(pPr, s.pPr);
      rPr = mergeProps(rPr, s.rPr);
      Object.keys(s.tblStylePr || {}).forEach((cond) => {
        const prev = tblStylePr[cond] || { pPr: {}, rPr: {}, tblPr: {}, tcPr: {} };
        const next = s.tblStylePr[cond];
        tblStylePr[cond] = {
          pPr: mergeProps(prev.pPr, next.pPr),
          rPr: mergeProps(prev.rPr, next.rPr),
          tblPr: mergeProps(prev.tblPr, next.tblPr),
          tcPr: mergeProps(prev.tcPr, next.tcPr),
        };
      });
    });
    return { tblPr, tcPr, pPr, rPr, tblStylePr, hasExplicitStyle: chain.length > 0 };
  }

  /* ==================== NUMBERING ENGINE ==================== */
  function toRoman(num, lower) {
    const table = [
      [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'],
      [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'],
      [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
    ];
    let n = Math.max(1, num);
    let out = '';
    for (const [v, sym] of table) {
      while (n >= v) {
        out += sym;
        n -= v;
      }
    }
    return lower ? out.toLowerCase() : out;
  }

  function toAlpha(num, lower) {
    let n = Math.max(1, num);
    let s = '';
    while (n > 0) {
      n -= 1;
      s = String.fromCharCode(65 + (n % 26)) + s;
      n = Math.floor(n / 26);
    }
    return lower ? s.toLowerCase() : s;
  }

  function formatCounter(val, numFmt) {
    const fmt = (numFmt || 'decimal').toLowerCase();
    if (fmt === 'decimalzero') return val < 10 ? `0${val}` : String(val);
    if (fmt === 'lowerroman') return toRoman(val, true);
    if (fmt === 'upperroman') return toRoman(val, false);
    if (fmt === 'lowerletter') return toAlpha(val, true);
    if (fmt === 'upperletter') return toAlpha(val, false);
    if (fmt === 'none') return '';
    return String(val);
  }

  function normalizeBulletGlyph(rawText) {
    if (!rawText) return '•';
    const ch = rawText.charCodeAt(0);
    // Symbol / Wingdings private-use bullet glyphs
    if (ch >= 0xf000 && ch <= 0xf0ff) {
      if (ch === 0xf0b7 || ch === 0xf06c || ch === 0xf09f) return '•';
      if (ch === 0xf06f || ch === 0xf0a1) return '◦';
      if (ch === 0xf0a7 || ch === 0xf0a8 || ch === 0xf06e) return '▪';
      if (ch === 0xf0fc) return '✓';
      return '•';
    }
    return rawText;
  }

  function parseNumbering(numRoot, themeColors) {
    const abstractNums = {};
    const nums = {};
    if (!numRoot) return { abstractNums, nums, counters: {} };

    directChildren(numRoot, 'abstractNum').forEach((an) => {
      const aid = attr(an, 'abstractNumId');
      if (aid === null) return;
      const lvls = {};
      directChildren(an, 'lvl').forEach((lvl) => {
        const ilvl = parseInt(attr(lvl, 'ilvl'), 10) || 0;
        const startEl = firstChild(lvl, 'start');
        const fmtEl = firstChild(lvl, 'numFmt');
        const txtEl = firstChild(lvl, 'lvlText');
        lvls[ilvl] = {
          start: startEl ? parseInt(attr(startEl, 'val'), 10) || 1 : 1,
          numFmt: fmtEl ? attr(fmtEl, 'val') || 'decimal' : 'decimal',
          lvlText: txtEl ? attr(txtEl, 'val') || '' : '',
          pPr: parseParaProps(firstChild(lvl, 'pPr'), themeColors),
          rPr: parseRunProps(firstChild(lvl, 'rPr'), themeColors),
        };
      });
      abstractNums[aid] = lvls;
    });

    directChildren(numRoot, 'num').forEach((numEl) => {
      const nid = attr(numEl, 'numId');
      const aidEl = firstChild(numEl, 'abstractNumId');
      if (!nid || !aidEl) return;
      const aid = attr(aidEl, 'val');
      const overrides = {};
      directChildren(numEl, 'lvlOverride').forEach((ov) => {
        const ilvl = parseInt(attr(ov, 'ilvl'), 10) || 0;
        const startOv = firstChild(ov, 'startOverride');
        const lvlOv = firstChild(ov, 'lvl');
        overrides[ilvl] = {
          startOverride: startOv ? parseInt(attr(startOv, 'val'), 10) : null,
          lvl: lvlOv
            ? {
                start: (firstChild(lvlOv, 'start') && parseInt(attr(firstChild(lvlOv, 'start'), 'val'), 10)) || 1,
                numFmt: (firstChild(lvlOv, 'numFmt') && attr(firstChild(lvlOv, 'numFmt'), 'val')) || 'decimal',
                lvlText: (firstChild(lvlOv, 'lvlText') && attr(firstChild(lvlOv, 'lvlText'), 'val')) || '',
                pPr: parseParaProps(firstChild(lvlOv, 'pPr'), themeColors),
                rPr: parseRunProps(firstChild(lvlOv, 'rPr'), themeColors),
              }
            : null,
        };
      });
      nums[nid] = { abstractNumId: aid, overrides };
    });

    return { abstractNums, nums, counters: {} };
  }

  function nextListMarker(numDb, numId, ilvl) {
    const numDef = numDb.nums[numId];
    if (!numDef) return null;
    const baseLvls = numDb.abstractNums[numDef.abstractNumId] || {};
    const ov = numDef.overrides[ilvl];
    const lvlDef = (ov && ov.lvl) || baseLvls[ilvl];
    if (!lvlDef) return null;

    if (!numDb.counters[numId]) numDb.counters[numId] = {};
    const state = numDb.counters[numId];
    const startVal = ov && Number.isFinite(ov.startOverride) ? ov.startOverride : lvlDef.start || 1;
    state[ilvl] = state[ilvl] === undefined ? startVal : state[ilvl] + 1;
    // Reset deeper levels
    Object.keys(state).forEach((k) => {
      if (parseInt(k, 10) > ilvl) delete state[k];
    });

    const fmt = (lvlDef.numFmt || 'bullet').toLowerCase();
    let text = '';
    if (fmt === 'bullet') {
      text = normalizeBulletGlyph(lvlDef.lvlText);
    } else if (fmt === 'none') {
      text = '';
    } else {
      text = (lvlDef.lvlText || `%${ilvl + 1}.`).replace(/%([1-9])/g, (_, d) => {
        const idx = parseInt(d, 10) - 1;
        const lv = baseLvls[idx];
        const c = state[idx] !== undefined ? state[idx] : (lv ? lv.start : 1);
        return formatCounter(c, lv ? lv.numFmt : 'decimal');
      });
    }
    return { text, pPr: lvlDef.pPr || {}, rPr: lvlDef.rPr || {} };
  }

  /* ==================== COLUMN WIDTHS & TABLE HELPERS ==================== */
  function computeColWidths(gridTwips, tcWGridSamples, colCount) {
    const count = Math.max(1, colCount || gridTwips.length || 1);
    let widths = [];
    for (let i = 0; i < count; i++) {
      const g = gridTwips[i];
      widths.push(Number.isFinite(g) && g > 0 ? g : 0);
    }

    // Detect uniform python-docx grid where real tcW widths differ per column
    const positiveGrid = widths.filter((w) => w > 0);
    const gridLooksUniform =
      positiveGrid.length === count &&
      positiveGrid.length > 1 &&
      Math.max(...positiveGrid) - Math.min(...positiveGrid) <= 10;

    let sampleUseful = false;
    if (tcWGridSamples && tcWGridSamples.length === count) {
      const posSamples = tcWGridSamples.filter((w) => Number.isFinite(w) && w > 0);
      if (posSamples.length >= Math.max(2, Math.floor(count * 0.6))) {
        const maxS = Math.max(...posSamples);
        const minS = Math.min(...posSamples);
        if (gridLooksUniform && maxS - minS > 20) sampleUseful = true;
        if (positiveGrid.length < count) sampleUseful = true;
      }
    }

    if (sampleUseful) {
      const fallback = positiveGrid.length ? Math.round(positiveGrid.reduce((a, b) => a + b, 0) / positiveGrid.length) : 1440;
      widths = widths.map((g, i) => (tcWGridSamples[i] > 0 ? tcWGridSamples[i] : g || fallback));
    } else if (positiveGrid.length < count) {
      const fallback = positiveGrid.length ? Math.round(positiveGrid.reduce((a, b) => a + b, 0) / positiveGrid.length) : Math.round(9638 / count);
      widths = widths.map((g) => (g > 0 ? g : fallback));
    }

    const total = widths.reduce((a, b) => a + b, 0) || count * 1440;
    const pcts = widths.map((w) => +((w / total) * 100).toFixed(2));
    // Mobile minimum width for wide tables (>= 3 columns)
    const estPx = widths.reduce((sum, w) => sum + Math.max(82, Math.min(220, Math.round(w / 15))), 0);
    const minTablePx = Math.max(Math.min(count * 92, 920), Math.min(1100, estPx));
    return { widths, pcts, totalTwips: total, minTablePx };
  }

  /* ==================== RELATIONSHIPS & IMAGES ==================== */
  function parseRels(relsRoot) {
    const map = {};
    if (!relsRoot) return map;
    directChildren(relsRoot, 'Relationship').forEach((rel) => {
      const id = attr(rel, 'Id');
      const target = attr(rel, 'Target');
      const mode = attr(rel, 'TargetMode') || '';
      const type = attr(rel, 'Type') || '';
      if (id && target) {
        map[id] = { target, mode, type };
      }
    });
    return map;
  }

  function resolveMediaZipPath(target) {
    const clean = String(target || '').replace(/\\/g, '/');
    if (clean.startsWith('/')) return clean.slice(1);
    if (clean.startsWith('word/')) return clean;
    if (clean.startsWith('../')) return clean.replace(/^\.\.\//, '');
    return `word/${clean}`;
  }

  async function loadImagesFromRels(zip, rels) {
    const dataUrls = {};
    if (!zip || !rels) return dataUrls;
    const ids = Object.keys(rels);
    for (let i = 0; i < ids.length; i++) {
      const id = ids[i];
      const info = rels[id];
      if (!info || info.mode.toLowerCase() === 'external') continue;
      if (!/\/image$/i.test(info.type) && !/^media\//i.test(info.target)) continue;
      const zPath = resolveMediaZipPath(info.target);
      const file = zip.file(zPath);
      if (!file) continue;
      const ext = zPath.split('.').pop().toLowerCase();
      const mime = MIME_BY_EXT[ext] || 'application/octet-stream';
      try {
        const b64 = await file.async('base64');
        dataUrls[id] = `data:${mime};base64,${b64}`;
      } catch {
        // Ignore single broken media item
      }
    }
    return dataUrls;
  }

  /* ==================== STYLE -> CSS CONVERTERS ==================== */
  function buildRunCss(rPr) {
    const css = {};
    if (rPr.bold === true) css['font-weight'] = '700';
    else if (rPr.bold === false) css['font-weight'] = '400';

    if (rPr.italic === true) css['font-style'] = 'italic';
    else if (rPr.italic === false) css['font-style'] = 'normal';

    const deco = [];
    if (rPr.underline) deco.push('underline');
    if (rPr.strike) deco.push('line-through');
    if (deco.length) css['text-decoration'] = deco.join(' ');

    if (rPr.fontSizePt) css['font-size'] = `${rPr.fontSizePt}pt`;
    if (rPr.color) css['color'] = rPr.color;
    if (rPr.highlight) css['background-color'] = rPr.highlight;
    else if (rPr.bg) css['background-color'] = rPr.bg;
    if (rPr.vertAlign) css['vertical-align'] = rPr.vertAlign === 'superscript' ? 'super' : 'sub';
    if (rPr.fontFamily) {
      css['font-family'] = `'${rPr.fontFamily}', 'Malgun Gothic', 'Pretendard', -apple-system, sans-serif`;
    }
    return styleObjToString(css);
  }

  function buildParaCss(pPr, inTable) {
    const css = {};
    if (pPr.align) css['text-align'] = pPr.align;

    const mt = pPr.spaceBeforePt !== undefined && pPr.spaceBeforePt !== null ? Math.max(0, pPr.spaceBeforePt) : 0;
    const mb =
      pPr.spaceAfterPt !== undefined && pPr.spaceAfterPt !== null
        ? Math.max(0, pPr.spaceAfterPt)
        : inTable
          ? 2.5
          : 6;
    css['margin-top'] = `${mt}pt`;
    css['margin-bottom'] = `${mb}pt`;

    if (pPr.lineHeight) css['line-height'] = String(pPr.lineHeight);
    else if (pPr.lineHeightPt) css['line-height'] = `${pPr.lineHeightPt}pt`;

    if (pPr.indLeftPt) {
      css['margin-left'] = `${Math.max(0, Math.min(72, pPr.indLeftPt))}pt`;
    }
    if (pPr.indRightPt) {
      css['margin-right'] = `${Math.max(0, Math.min(72, pPr.indRightPt))}pt`;
    }
    if (pPr.indHangingPt) {
      const h = Math.max(0, Math.min(36, pPr.indHangingPt));
      css['text-indent'] = `-${h}pt`;
      const baseLeft = pPr.indLeftPt ? Math.max(0, Math.min(72, pPr.indLeftPt)) : h;
      css['padding-left'] = `${baseLeft}pt`;
      delete css['margin-left'];
    } else if (pPr.indFirstLinePt) {
      css['text-indent'] = `${Math.max(0, Math.min(48, pPr.indFirstLinePt))}pt`;
    }

    let hasVisibleBorder = false;
    if (pPr.borders) {
      ['top', 'bottom', 'left', 'right'].forEach((side) => {
        const b = pPr.borders[side];
        if (!b) return;
        css[`border-${side}`] = b.css;
        if (!b.isNone) {
          hasVisibleBorder = true;
          if (b.spacePt > 0) css[`padding-${side}`] = `${b.spacePt}pt`;
          else if (side === 'left' || side === 'right') css[`padding-${side}`] = '6px';
        }
      });
    }

    if (pPr.bg) {
      css['background-color'] = pPr.bg;
      if (!hasVisibleBorder) css['padding'] = '4px 8px';
      else if (!css['padding-left'] && !css['padding-right']) {
        css['padding-left'] = '8px';
        css['padding-right'] = '8px';
      }
      if (!css['padding-top']) css['padding-top'] = '3px';
      if (!css['padding-bottom']) css['padding-bottom'] = '3px';
      css['box-sizing'] = 'border-box';
    }
    return styleObjToString(css);
  }

  /* ==================== DOCUMENT RENDERER ==================== */
  function createContext(opts) {
    return {
      themeColors: opts.themeColors,
      stylesDb: opts.stylesDb,
      numDb: opts.numDb,
      rels: opts.rels,
      imageUrls: opts.imageUrls,
      stats: { paragraphs: 0, tables: 0, images: 0, themeColors: Object.keys(opts.themeColors).length },
    };
  }

  function renderDrawing(ctx, containerEl) {
    let html = '';
    const blips = descendants(containerEl, 'blip');
    const imagedatas = blips.length ? [] : descendants(containerEl, 'imagedata');
    const targets = blips.length ? blips : imagedatas;

    const extent = firstDescendant(containerEl, 'extent');
    let widthStyle = '';
    if (extent) {
      const cx = Number(attr(extent, 'cx'));
      if (Number.isFinite(cx) && cx > 0) {
        const px = Math.round(cx / 9525);
        if (px > 16) widthStyle = `width:${px}px;`;
      }
    }

    targets.forEach((node) => {
      const rid = attr(node, 'embed') || attr(node, 'id');
      if (!rid || !ctx.imageUrls[rid]) return;
      ctx.stats.images += 1;
      html += `<img src="${ctx.imageUrls[rid]}" alt="" style="${widthStyle}max-width:100%;height:auto;display:inline-block;vertical-align:middle;" />`;
    });
    return html;
  }

  function renderRun(ctx, rEl, baseRPr) {
    const ownRPr = parseRunProps(firstChild(rEl, 'rPr'), ctx.themeColors);
    const charRPr = ownRPr.rStyle ? resolveCharStyle(ctx.stylesDb, ownRPr.rStyle) : {};
    const effRPr = mergeProps(mergeProps(baseRPr, charRPr), ownRPr);

    let inner = '';
    directChildren(rEl).forEach((ch) => {
      const tag = localName(ch);
      if (tag === 't') {
        const sp = attr(ch, 'space') === 'preserve';
        inner += preserveSpaces(ch.textContent || '', sp);
      } else if (tag === 'tab') {
        inner += '&emsp;';
      } else if (tag === 'br' || tag === 'cr') {
        inner += '<br/>';
      } else if (tag === 'drawing' || tag === 'pict') {
        inner += renderDrawing(ctx, ch);
      } else if (tag === 'noBreakHyphen') {
        inner += '&#8209;';
      } else if (tag === 'softHyphen') {
        inner += '&shy;';
      }
    });

    if (!inner) return '';
    const css = buildRunCss(effRPr);
    if (effRPr.vertAlign === 'superscript') return `<sup style="${css}">${inner}</sup>`;
    if (effRPr.vertAlign === 'subscript') return `<sub style="${css}">${inner}</sub>`;
    return css ? `<span style="${css}">${inner}</span>` : inner;
  }

  function renderRunContainers(ctx, parentEl, baseRPr) {
    let html = '';
    directChildren(parentEl).forEach((ch) => {
      const tag = localName(ch);
      if (tag === 'r') {
        html += renderRun(ctx, ch, baseRPr);
      } else if (tag === 'hyperlink') {
        const rid = attr(ch, 'id');
        const anchor = attr(ch, 'anchor');
        let href = '';
        if (rid && ctx.rels[rid]) href = sanitizeUrl(ctx.rels[rid].target);
        else if (anchor) href = sanitizeUrl(`#${anchor}`);
        const inner = renderRunContainers(ctx, ch, mergeProps(baseRPr, { color: baseRPr.color || '#1D4ED8', underline: true }));
        if (href && inner) {
          html += `<a href="${escapeHtml(href)}" target="_blank" rel="noopener noreferrer" style="color:${baseRPr.color || '#1D4ED8'};text-decoration:underline;">${inner}</a>`;
        } else {
          html += inner;
        }
      } else if (tag === 'ins' || tag === 'smartTag' || tag === 'sdt') {
        const sdtContent = tag === 'sdt' ? firstChild(ch, 'sdtContent') : ch;
        if (sdtContent) html += renderRunContainers(ctx, sdtContent, baseRPr);
      } else if (tag === 'fldSimple') {
        html += renderRunContainers(ctx, ch, baseRPr);
      }
      // Skip w:del (deleted tracked changes) and w:bookmarkStart/End
    });
    return html;
  }

  function detectHeadingTag(styleName, outlineLvl) {
    const s = String(styleName || '').toLowerCase();
    if (s === 'heading 1' || s === 'heading1' || s === 'title' || outlineLvl === 0) return 'h1';
    if (s === 'heading 2' || s === 'heading2' || outlineLvl === 1) return 'h2';
    if (s === 'heading 3' || s === 'heading3' || outlineLvl === 2) return 'h3';
    return 'p';
  }

  function renderParagraph(ctx, pEl, opts) {
    ctx.stats.paragraphs += 1;
    const inTable = !!(opts && opts.inTable);
    const tblPPr = (opts && opts.tblPPr) || {};
    const tblRPr = (opts && opts.tblRPr) || {};

    const ownPPr = parseParaProps(firstChild(pEl, 'pPr'), ctx.themeColors);
    const st = resolveParaStyle(ctx.stylesDb, ownPPr.pStyle);

    let effPPr = mergeProps(mergeProps(st.pPr, tblPPr), ownPPr);
    let effRPr = mergeProps(mergeProps(st.rPr, tblRPr), {});

    // Check paragraph-level rPr defaults inside pPr
    const pPrEl = firstChild(pEl, 'pPr');
    const pOwnRPr = pPrEl ? parseRunProps(firstChild(pPrEl, 'rPr'), ctx.themeColors) : {};
    effRPr = mergeProps(effRPr, pOwnRPr);

    let markerHtml = '';
    if (effPPr.numId && effPPr.numId !== '0') {
      const m = nextListMarker(ctx.numDb, effPPr.numId, effPPr.ilvl || 0);
      if (m) {
        effPPr = mergeProps(m.pPr, effPPr);
        const markerRPr = mergeProps(effRPr, m.rPr);
        const markerCss = buildRunCss(markerRPr);
        if (m.text) {
          markerHtml = `<span class="docx-list-marker" style="${markerCss}">${escapeHtml(m.text)}</span>`;
        }
      }
    }

    const inner = renderRunContainers(ctx, pEl, effRPr);
    const tag = inTable ? 'p' : detectHeadingTag(st.styleName || ownPPr.pStyle, effPPr.outlineLvl);
    const css = buildParaCss(effPPr, inTable);
    const cls = inner || markerHtml ? 'docx-p' : 'docx-p docx-empty';
    const body = markerHtml + inner || '&nbsp;';
    return `<${tag} class="${cls}" style="${css}">${body}</${tag}>`;
  }

  function applyConditionalTableStyles(tblStyle, tblLook, rIdx, rowCount, cStart, cEnd, colCount) {
    let pPr = {};
    let rPr = {};
    let tcPr = {};
    const tsp = tblStyle.tblStylePr || {};
    const look = tblLook || { firstRow: true, lastRow: false, firstCol: false, lastCol: false, noHBand: false, noVBand: true };

    const applyCond = (name) => {
      const d = tsp[name];
      if (!d) return;
      pPr = mergeProps(pPr, d.pPr);
      rPr = mergeProps(rPr, d.rPr);
      tcPr = mergeProps(tcPr, d.tcPr);
    };

    applyCond('wholeTable');
    if (!look.noHBand) {
      const bodyRow = look.firstRow ? rIdx - 1 : rIdx;
      if (bodyRow >= 0) {
        applyCond(bodyRow % 2 === 0 ? 'band1Horz' : 'band2Horz');
      }
    }
    if (!look.noVBand) {
      const bodyCol = look.firstCol ? cStart - 1 : cStart;
      if (bodyCol >= 0) {
        applyCond(bodyCol % 2 === 0 ? 'band1Vert' : 'band2Vert');
      }
    }
    if (look.firstCol && cStart === 0) applyCond('firstCol');
    if (look.lastCol && cEnd === colCount - 1) applyCond('lastCol');
    if (look.lastRow && rIdx === rowCount - 1) applyCond('lastRow');
    if (look.firstRow && rIdx === 0) applyCond('firstRow');
    return { pPr, rPr, tcPr };
  }

  function resolveCellBorderCss(side, tableBorders, condBorders, cellBorders, isOuterEdge) {
    if (cellBorders && cellBorders[side]) {
      return cellBorders[side].css;
    }
    if (condBorders && condBorders[side]) {
      return condBorders[side].css;
    }
    if (isOuterEdge) {
      if (tableBorders && tableBorders[side]) return tableBorders[side].css;
      return 'none';
    }
    const insideKey = side === 'top' || side === 'bottom' ? 'insideH' : 'insideV';
    if (condBorders && condBorders[insideKey]) return condBorders[insideKey].css;
    if (tableBorders && tableBorders[insideKey]) return tableBorders[insideKey].css;
    return 'none';
  }

  function renderTable(ctx, tblEl) {
    ctx.stats.tables += 1;
    const tblPrEl = firstChild(tblEl, 'tblPr');
    const ownTblPr = parseTblProps(tblPrEl, ctx.themeColors);
    const tblStyle = resolveTableStyle(ctx.stylesDb, ownTblPr.tblStyle);
    const effTblPr = mergeProps(tblStyle.tblPr, ownTblPr);
    const tblBorders = mergeProps(tblStyle.tblPr.borders, ownTblPr.borders);
    const tblLook = ownTblPr.tblLook || tblStyle.tblPr.tblLook;
    const defaultMar = effTblPr.cellMar || { top: 6, bottom: 6, left: 8, right: 8 };

    // Read <w:tblGrid><w:gridCol w:w="..."/>
    const tblGridEl = firstChild(tblEl, 'tblGrid');
    const gridTwips = tblGridEl
      ? directChildren(tblGridEl, 'gridCol').map((gc) => Number(attr(gc, 'w')) || 0)
      : [];

    const trEls = [];
    directChildren(tblEl).forEach((ch) => {
      const tag = localName(ch);
      if (tag === 'tr') trEls.push(ch);
      else if (tag === 'sdt') {
        const sc = firstChild(ch, 'sdtContent');
        if (sc) directChildren(sc, 'tr').forEach((tr) => trEls.push(tr));
      }
    });
    if (!trEls.length) return '';

    // Pre-pass rows to build matrix and track gridSpan / vMerge
    const rows = [];
    let maxCols = gridTwips.length;
    const tcWGridSamples = [];
    const activeVMerge = {};

    trEls.forEach((trEl, rIdx) => {
      const trPrEl = firstChild(trEl, 'trPr');
      const isHeaderTr = !!(trPrEl && firstChild(trPrEl, 'tblHeader'));
      const trHeightEl = trPrEl ? firstChild(trPrEl, 'trHeight') : null;
      const trHeightPt = trHeightEl ? twipsToPt(attr(trHeightEl, 'val')) : null;

      const rowCells = [];
      let colCursor = 0;

      directChildren(trEl).forEach((ch) => {
        if (localName(ch) !== 'tc') return;
        const tcPr = parseTcProps(firstChild(ch, 'tcPr'), ctx.themeColors);
        const span = tcPr.gridSpan || 1;
        const cStart = colCursor;
        const cEnd = cStart + span - 1;
        colCursor += span;
        if (colCursor > maxCols) maxCols = colCursor;

        if (span === 1 && tcPr.tcW && tcPr.tcW.type === 'dxa' && !tcWGridSamples[cStart]) {
          tcWGridSamples[cStart] = tcPr.tcW.w;
        }

        if (tcPr.vMerge === 'continue' && activeVMerge[cStart]) {
          activeVMerge[cStart].rowspan += 1;
          return;
        }

        const cellObj = {
          el: ch,
          tcPr,
          rIdx,
          cStart,
          cEnd,
          colspan: span,
          rowspan: 1,
          isHeaderTr,
        };
        if (tcPr.vMerge === 'restart') {
          activeVMerge[cStart] = cellObj;
        } else {
          delete activeVMerge[cStart];
        }
        rowCells.push(cellObj);
      });

      rows.push({ cells: rowCells, trHeightPt, isHeaderTr });
    });

    const colCount = Math.max(1, maxCols);
    const { pcts, minTablePx } = computeColWidths(gridTwips, tcWGridSamples, colCount);

    let colgroup = '<colgroup>';
    for (let i = 0; i < colCount; i++) {
      colgroup += `<col style="width:${pcts[i]}%;" />`;
    }
    colgroup += '</colgroup>';

    const rowCount = rows.length;
    let bodyHtml = '';
    rows.forEach((row, rIdx) => {
      const trStyle = row.trHeightPt ? ` style="height:${row.trHeightPt}pt;"` : '';
      bodyHtml += `<tr${trStyle}>`;
      row.cells.forEach((cell) => {
        const cond = applyConditionalTableStyles(tblStyle, tblLook, rIdx, rowCount, cell.cStart, cell.cEnd, colCount);
        const effTcPr = mergeProps(mergeProps(tblStyle.tcPr, cond.tcPr), cell.tcPr);
        const cellPPr = mergeProps(tblStyle.pPr, cond.pPr);
        const cellRPr = mergeProps(tblStyle.rPr, cond.rPr);

        const css = {};
        const bg = effTcPr.bg || effTblPr.bg;
        if (bg) css['background-color'] = bg;
        if (effTcPr.vAlign) css['vertical-align'] = effTcPr.vAlign;

        const mar = mergeProps(defaultMar, effTcPr.cellMar);
        css['padding'] = `${mar.top ?? 6}px ${mar.right ?? 8}px ${mar.bottom ?? 6}px ${mar.left ?? 8}px`;
        css['box-sizing'] = 'border-box';

        // Borders with accurate outer/inside edge mapping
        const isTopOuter = rIdx === 0;
        const isBottomOuter = rIdx + cell.rowspan - 1 === rowCount - 1;
        const isLeftOuter = cell.cStart === 0;
        const isRightOuter = cell.cEnd === colCount - 1;

        css['border-top'] = resolveCellBorderCss('top', tblBorders, cond.tcPr.borders, cell.tcPr.borders, isTopOuter);
        css['border-bottom'] = resolveCellBorderCss('bottom', tblBorders, cond.tcPr.borders, cell.tcPr.borders, isBottomOuter);
        css['border-left'] = resolveCellBorderCss('left', tblBorders, cond.tcPr.borders, cell.tcPr.borders, isLeftOuter);
        css['border-right'] = resolveCellBorderCss('right', tblBorders, cond.tcPr.borders, cell.tcPr.borders, isRightOuter);

        // Guard against unreadable white text on white/transparent background from tblStylePr
        if (cellRPr.color && /^#?f{6}$/i.test(cellRPr.color) && (!bg || /^#?f{6}$/i.test(bg))) {
          delete cellRPr.color;
        }

        const isDataHeaderCell =
          colCount > 1 &&
          rowCount > 1 &&
          (cell.isHeaderTr || (rIdx === 0 && tblLook && tblLook.firstRow && bg && !/^#?f{6}$/i.test(bg)));
        const tag = isDataHeaderCell ? 'th' : 'td';
        const attrs = [];
        if (cell.colspan > 1) attrs.push(`colspan="${cell.colspan}"`);
        if (cell.rowspan > 1) attrs.push(`rowspan="${cell.rowspan}"`);
        attrs.push(`style="${styleObjToString(css)}"`);

        const inner = renderBlockChildren(ctx, cell.el, {
          inTable: true,
          tblPPr: cellPPr,
          tblRPr: cellRPr,
        });
        bodyHtml += `<${tag} ${attrs.join(' ')}>${inner || '&nbsp;'}</${tag}>`;
      });
      bodyHtml += '</tr>';
    });

    if (colCount === 1) {
      return `<table class="docx-tbl docx-tbl-card" style="width:100%;border-collapse:collapse;">${colgroup}<tbody>${bodyHtml}</tbody></table>`;
    }
    if (colCount === 2) {
      return `<div class="word-table-scroll" data-cols="2"><table class="docx-tbl docx-tbl-2col" style="width:100%;border-collapse:collapse;">${colgroup}<tbody>${bodyHtml}</tbody></table></div>`;
    }
    return `<div class="word-table-scroll" data-cols="${colCount}"><table class="docx-tbl docx-tbl-wide" style="--docx-tbl-min-w:${minTablePx}px;border-collapse:collapse;">${colgroup}<tbody>${bodyHtml}</tbody></table></div>`;
  }

  function renderBlockChildren(ctx, containerEl, opts) {
    let html = '';
    directChildren(containerEl).forEach((ch) => {
      const tag = localName(ch);
      if (tag === 'p') {
        html += renderParagraph(ctx, ch, opts);
      } else if (tag === 'tbl') {
        html += renderTable(ctx, ch);
      } else if (tag === 'sdt') {
        const sc = firstChild(ch, 'sdtContent');
        if (sc) html += renderBlockChildren(ctx, sc, opts);
      }
    });
    return html;
  }

  /* ==================== PUBLIC API ==================== */
  async function convertDocxToStyledHtml(arrayBuffer) {
    const JSZipCtor = (typeof JSZip !== 'undefined' ? JSZip : root && root.JSZip);
    if (!JSZipCtor) {
      throw new Error('JSZip library is not loaded');
    }

    const zip = await JSZipCtor.loadAsync(arrayBuffer);
    const readXml = async (path) => {
      const f = zip.file(path);
      if (!f) return null;
      return parseXml(await f.async('string'));
    };

    const [docRoot, stylesRoot, themeRoot, numRoot, relsRoot] = await Promise.all([
      readXml('word/document.xml'),
      readXml('word/styles.xml'),
      readXml('word/theme/theme1.xml'),
      readXml('word/numbering.xml'),
      readXml('word/_rels/document.xml.rels'),
    ]);

    if (!docRoot) {
      throw new Error('Invalid DOCX: word/document.xml not found');
    }

    const themeColors = parseThemeColors(themeRoot);
    const stylesDb = parseStyles(stylesRoot, themeColors);
    const numDb = parseNumbering(numRoot, themeColors);
    const rels = parseRels(relsRoot);
    const imageUrls = await loadImagesFromRels(zip, rels);

    const ctx = createContext({ themeColors, stylesDb, numDb, rels, imageUrls });
    const body = firstChild(docRoot, 'body') || docRoot;
    const html = renderBlockChildren(ctx, body, { inTable: false });

    return {
      html: html || '<p class="docx-p">(빈 문서)</p>',
      stats: ctx.stats,
    };
  }

  const DocxStyleEngine = {
    convertDocxToStyledHtml,
    applyTintShade,
    parseBorderCss,
    computeColWidths,
    escapeHtml,
    sanitizeUrl,
    twipsToPt,
    twipsToPx,
  };

  if (root) root.DocxStyleEngine = DocxStyleEngine;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = DocxStyleEngine;
  }
})(typeof window !== 'undefined' ? window : typeof globalThis !== 'undefined' ? globalThis : null);
