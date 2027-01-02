/* ============================================================================
 * NewtOffice AI Suite (office-ai.js)
 * - Monochrome SVG Icon Kit (zero OS emoji UI chrome)
 * - Excel Undo/Redo Manager (multi-step + batch snapshot)
 * - Deterministic Patch Applier (9 ops, Total-row auto-insert & SUM shift)
 * - 2-Row Full-Width AI Composer (Gemini Flash + Local Antigravity `agy`)
 * - Camera / Voice (Web Speech ko-KR) / Smart Paste + Diff Preview Flow
 * - Mobile Card Row Input Form (Form View) & Smart Quick Input Bar (Tap-Ref)
 * - Home Server Cloud Sync (assistant-hub SQLite + PIN Auth) + Format Sheet
 * - Dynamic visualViewport & Dock Height Tracking + PWA Service Worker
 * ============================================================================ */
(function (root) {
  'use strict';

  /* ==================== 1. PURE EXCEL PATCH UTILITIES ==================== */
  function colToLetter(c) {
    let idx = c;
    let out = '';
    while (idx >= 0) {
      out = String.fromCharCode((idx % 26) + 65) + out;
      idx = Math.floor(idx / 26) - 1;
    }
    return out;
  }

  function letterToCol(str) {
    const s = String(str || '').toUpperCase().trim();
    if (!/^[A-Z]+$/.test(s)) return -1;
    let col = 0;
    for (let i = 0; i < s.length; i++) {
      col = col * 26 + (s.charCodeAt(i) - 64);
    }
    return col - 1;
  }

  function parseA1(a1) {
    if (typeof a1 !== 'string') return null;
    const m = a1.trim().match(/^\$?([A-Za-z]{1,3})\$?(\d{1,6})$/);
    if (!m) return null;
    const r = parseInt(m[2], 10) - 1;
    const c = letterToCol(m[1]);
    if (r < 0 || c < 0) return null;
    return { r, c };
  }

  function parseRange(rangeStr) {
    if (typeof rangeStr !== 'string') return null;
    const parts = rangeStr.trim().split(':').map((p) => p.trim());
    if (parts.length === 1) {
      const p1 = parseA1(parts[0]);
      if (!p1) return null;
      return { r1: p1.r, c1: p1.c, r2: p1.r, c2: p1.c };
    }
    if (parts.length === 2) {
      const p1 = parseA1(parts[0]);
      const p2 = parseA1(parts[1]);
      if (!p1 || !p2) return null;
      return {
        r1: Math.min(p1.r, p2.r),
        c1: Math.min(p1.c, p2.c),
        r2: Math.max(p1.r, p2.r),
        c2: Math.max(p1.c, p2.c),
      };
    }
    return null;
  }

  function getMaxPopulatedRow(sheet) {
    if (!sheet || !sheet.cells) return -1;
    let maxR = -1;
    Object.keys(sheet.cells).forEach((k) => {
      const cell = sheet.cells[k];
      if (!cell || String(cell.raw ?? '').trim() === '') return;
      const r = parseInt(k.split(',')[0], 10);
      if (!Number.isNaN(r) && r > maxR) maxR = r;
    });
    return maxR;
  }

  function detectTotalRowIndex(sheet) {
    if (!sheet || !sheet.cells) return null;
    const maxR = getMaxPopulatedRow(sheet);
    if (maxR < 1) return null;
    for (let r = maxR; r >= Math.max(1, maxR - 2); r--) {
      const c0 = String(sheet.cells[`${r},0`]?.raw || '').trim();
      const c1 = String(sheet.cells[`${r},1`]?.raw || '').trim();
      const labelMatch = /^(합계|총계|소계|누계|total|sum|subtotal)\b/i.test(c0) || /^(합계|총계|total|sum)\b/i.test(c1);
      if (labelMatch) return r;
      for (let c = 0; c < (sheet.cols || 15); c++) {
        const raw = String(sheet.cells[`${r},${c}`]?.raw || '');
        if (/^=\s*(SUM|SUBTOTAL|AVERAGE)\s*\(/i.test(raw)) {
          return r;
        }
      }
    }
    return null;
  }

  function getNextEmptyRow(sheet) {
    const maxR = getMaxPopulatedRow(sheet);
    return maxR < 0 ? 0 : maxR + 1;
  }

  function shiftFormulaReferences(formula, insertAtRow, delta) {
    if (typeof formula !== 'string' || !formula.startsWith('=') || !delta) return formula;
    const insertRow1 = insertAtRow + 1;
    const segments = formula.split(/("(?:""|[^"])*")/g);
    for (let i = 0; i < segments.length; i++) {
      if (i % 2 === 1) continue;
      segments[i] = segments[i].replace(
        /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6}):(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6})/g,
        (match, c1d, c1, r1d, r1s, c2d, c2, r2d, r2s) => {
          let r1 = parseInt(r1s, 10);
          let r2 = parseInt(r2s, 10);
          const lo = Math.min(r1, r2);
          const hi = Math.max(r1, r2);
          if (lo >= insertRow1) {
            r1 += delta;
            r2 += delta;
          } else if (hi >= insertRow1 - 1 && delta > 0 && lo < insertRow1) {
            if (r2 >= r1) r2 += delta;
            else r1 += delta;
          } else if (hi >= insertRow1 && delta < 0) {
            if (r2 >= r1) r2 = Math.max(r1, r2 + delta);
            else r1 = Math.max(r2, r1 + delta);
          }
          return `${c1d}${c1}${r1d}${Math.max(1, r1)}:${c2d}${c2}${r2d}${Math.max(1, r2)}`;
        }
      );
      segments[i] = segments[i].replace(
        /(?<![A-Za-z0-9_:])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6})(?![A-Za-z0-9_:(])/g,
        (match, cd, col, rd, rs) => {
          const r = parseInt(rs, 10);
          if (r >= insertRow1) {
            return `${cd}${col}${rd}${Math.max(1, r + delta)}`;
          }
          return match;
        }
      );
    }
    return segments.join('');
  }

  function translateFormulaRow(formula, fromRowIdx, toRowIdx) {
    if (typeof formula !== 'string' || !formula.startsWith('=')) return '';
    const diff = toRowIdx - fromRowIdx;
    if (diff === 0) return formula;
    const segments = formula.split(/("(?:""|[^"])*")/g);
    for (let i = 0; i < segments.length; i++) {
      if (i % 2 === 1) continue;
      segments[i] = segments[i].replace(
        /(?<![A-Za-z0-9_])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6})(?![A-Za-z0-9_(])/g,
        (match, cd, col, rd, rs) => {
          if (rd === '$') return match;
          const r = parseInt(rs, 10);
          const nextR = Math.max(1, r + diff);
          return `${cd}${col}${rd}${nextR}`;
        }
      );
    }
    return segments.join('');
  }

  function makeBlankSheet(name, rows, cols) {
    return {
      name: name || 'Sheet1',
      rows: Math.max(40, rows || 40),
      cols: Math.max(15, cols || 15),
      cells: {},
    };
  }

  function applyStyleProps(targetCell, styleObj) {
    const allowed = ['bold', 'italic', 'underline', 'border', 'align', 'color', 'bg', 'numFmt', 'comma', 'font', 'fontSize'];
    let changed = false;
    allowed.forEach((k) => {
      if (Object.prototype.hasOwnProperty.call(styleObj, k) && styleObj[k] !== undefined) {
        if (targetCell[k] !== styleObj[k]) {
          targetCell[k] = styleObj[k];
          changed = true;
        }
      }
    });
    return changed;
  }

  function findSheetIndex(sheets, name, fallbackIdx) {
    if (!name) return fallbackIdx;
    const idx = sheets.findIndex((s) => s.name === name);
    if (idx !== -1) return idx;
    const lowerIdx = sheets.findIndex((s) => String(s.name).toLowerCase() === String(name).toLowerCase());
    return lowerIdx !== -1 ? lowerIdx : fallbackIdx;
  }

  function ensureSize(sheet, r, c) {
    if (r >= sheet.rows) sheet.rows = Math.max(sheet.rows + 10, r + 5);
    if (c >= sheet.cols) sheet.cols = Math.max(sheet.cols + 5, c + 3);
  }

  function insertRowsInternal(sheet, atRow, rowsData, diffs) {
    const count = rowsData.length;
    if (count <= 0) return;
    const safeAt = Math.max(0, atRow);
    const newCells = {};
    Object.keys(sheet.cells).forEach((k) => {
      const [r, c] = k.split(',').map(Number);
      const cell = sheet.cells[k];
      if (r >= safeAt) {
        const nextCell = JSON.parse(JSON.stringify(cell));
        if (typeof nextCell.raw === 'string' && nextCell.raw.startsWith('=')) {
          const updated = shiftFormulaReferences(nextCell.raw, safeAt, count);
          if (updated !== nextCell.raw) {
            diffs.push({
              sheetName: sheet.name,
              a1: `${colToLetter(c)}${r + count + 1}`,
              r: r + count,
              c,
              oldRaw: nextCell.raw,
              newRaw: updated,
              styleChanged: false,
            });
            nextCell.raw = updated;
          }
        }
        newCells[`${r + count},${c}`] = nextCell;
      } else {
        newCells[k] = cell;
      }
    });
    sheet.cells = newCells;
    sheet.rows = Math.max(sheet.rows + count, safeAt + count + 5);

    rowsData.forEach((rowArr, offset) => {
      const r = safeAt + offset;
      (rowArr || []).forEach((val, c) => {
        ensureSize(sheet, r, c);
        const rawStr = val === null || val === undefined ? '' : String(val);
        if (rawStr !== '') {
          const refAbove = r > 1 ? sheet.cells[`${r - 1},${c}`] : null;
          const cellObj = { raw: rawStr, comma: true };
          if (refAbove && refAbove.numFmt && !String(rawStr).startsWith('=')) {
            cellObj.numFmt = refAbove.numFmt;
          }
          sheet.cells[`${r},${c}`] = cellObj;
          diffs.push({
            sheetName: sheet.name,
            a1: `${colToLetter(c)}${r + 1}`,
            r,
            c,
            oldRaw: '',
            newRaw: rawStr,
            styleChanged: false,
          });
        }
      });
    });
  }

  function applyActionsToSheets(sheetsInput, activeIdxInput, actions) {
    const sheets = JSON.parse(JSON.stringify(sheetsInput || []));
    let activeIdx = Math.max(0, Math.min(sheets.length - 1, activeIdxInput || 0));
    if (sheets.length === 0) {
      sheets.push(makeBlankSheet('Sheet1', 40, 15));
      activeIdx = 0;
    }
    const diffs = [];

    (actions || []).forEach((act) => {
      if (!act || !act.op) return;
      const op = act.op;

      if (op === 'add_sheet') {
        const name = String(act.name || `Sheet${sheets.length + 1}`).trim() || `Sheet${sheets.length + 1}`;
        let uniqueName = name;
        let suffix = 2;
        while (sheets.some((s) => s.name === uniqueName)) {
          uniqueName = `${name}_${suffix++}`;
        }
        const rows = Array.isArray(act.rows) ? act.rows : [];
        const maxCols = rows.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 0), 10);
        const newSh = makeBlankSheet(uniqueName, Math.max(40, rows.length + 15), Math.max(15, maxCols + 3));
        rows.forEach((rowArr, r) => {
          (rowArr || []).forEach((val, c) => {
            const rawStr = val === null || val === undefined ? '' : String(val);
            if (rawStr !== '') {
              newSh.cells[`${r},${c}`] = {
                raw: rawStr,
                comma: true,
                bold: r === 0,
                bg: r === 0 ? '#e8f3ec' : undefined,
              };
              diffs.push({
                sheetName: uniqueName,
                a1: `${colToLetter(c)}${r + 1}`,
                r,
                c,
                oldRaw: '',
                newRaw: rawStr,
                styleChanged: r === 0,
              });
            }
          });
        });
        sheets.push(newSh);
        activeIdx = sheets.length - 1;
        return;
      }

      if (op === 'switch_sheet') {
        const target = findSheetIndex(sheets, act.name, -1);
        if (target !== -1) activeIdx = target;
        return;
      }

      const targetIdx = findSheetIndex(sheets, act.sheet, activeIdx);
      const sheet = sheets[targetIdx];
      if (!sheet) return;
      if (!sheet.cells) sheet.cells = {};

      if (op === 'set_cells') {
        (act.cells || []).forEach((item) => {
          let coord = null;
          if (item.a1) coord = parseA1(item.a1);
          else if (typeof item.row === 'number' && typeof item.col === 'number') coord = { r: item.row, c: item.col };
          if (!coord || coord.r < 0 || coord.c < 0) return;
          ensureSize(sheet, coord.r, coord.c);
          const key = `${coord.r},${coord.c}`;
          const prev = sheet.cells[key];
          const oldRaw = prev ? String(prev.raw ?? '') : '';
          const newRaw = item.raw === null || item.raw === undefined ? '' : String(item.raw);
          if (!sheet.cells[key]) sheet.cells[key] = { raw: '', comma: true };
          sheet.cells[key].raw = newRaw;
          const styleChanged = applyStyleProps(sheet.cells[key], item);
          if (oldRaw !== newRaw || styleChanged) {
            diffs.push({
              sheetName: sheet.name,
              a1: `${colToLetter(coord.c)}${coord.r + 1}`,
              r: coord.r,
              c: coord.c,
              oldRaw,
              newRaw,
              styleChanged,
            });
          }
        });
      } else if (op === 'append_rows') {
        const rowsData = Array.isArray(act.rows) ? act.rows : [];
        if (!rowsData.length) return;
        const totalIdx = detectTotalRowIndex(sheet);
        if (totalIdx !== null && act.before_total !== false) {
          insertRowsInternal(sheet, totalIdx, rowsData, diffs);
        } else {
          const startR = getNextEmptyRow(sheet);
          rowsData.forEach((rowArr, offset) => {
            const r = startR + offset;
            (rowArr || []).forEach((val, c) => {
              ensureSize(sheet, r, c);
              const rawStr = val === null || val === undefined ? '' : String(val);
              if (rawStr !== '') {
                sheet.cells[`${r},${c}`] = { raw: rawStr, comma: true };
                diffs.push({
                  sheetName: sheet.name,
                  a1: `${colToLetter(c)}${r + 1}`,
                  r,
                  c,
                  oldRaw: '',
                  newRaw: rawStr,
                  styleChanged: false,
                });
              }
            });
          });
        }
      } else if (op === 'insert_rows') {
        const rowsData = Array.isArray(act.rows) ? act.rows : [];
        insertRowsInternal(sheet, typeof act.at_row === 'number' ? act.at_row : getNextEmptyRow(sheet), rowsData, diffs);
      } else if (op === 'delete_rows') {
        const atRow = typeof act.at_row === 'number' ? act.at_row : -1;
        const count = Math.max(1, act.count || 1);
        if (atRow < 0) return;
        const newCells = {};
        Object.keys(sheet.cells).forEach((k) => {
          const [r, c] = k.split(',').map(Number);
          if (r < atRow) {
            newCells[k] = sheet.cells[k];
          } else if (r >= atRow + count) {
            const nextCell = JSON.parse(JSON.stringify(sheet.cells[k]));
            if (typeof nextCell.raw === 'string' && nextCell.raw.startsWith('=')) {
              nextCell.raw = shiftFormulaReferences(nextCell.raw, atRow, -count);
            }
            newCells[`${r - count},${c}`] = nextCell;
          } else {
            diffs.push({
              sheetName: sheet.name,
              a1: `${colToLetter(c)}${r + 1}`,
              r,
              c,
              oldRaw: String(sheet.cells[k]?.raw ?? ''),
              newRaw: '(삭제)',
              styleChanged: false,
            });
          }
        });
        sheet.cells = newCells;
        sheet.rows = Math.max(10, sheet.rows - count);
      } else if (op === 'format_range') {
        const rng = parseRange(act.range);
        if (!rng || !act.style) return;
        for (let r = rng.r1; r <= rng.r2; r++) {
          for (let c = rng.c1; c <= rng.c2; c++) {
            ensureSize(sheet, r, c);
            const key = `${r},${c}`;
            if (!sheet.cells[key]) sheet.cells[key] = { raw: '', comma: true };
            if (applyStyleProps(sheet.cells[key], act.style)) {
              diffs.push({
                sheetName: sheet.name,
                a1: `${colToLetter(c)}${r + 1}`,
                r,
                c,
                oldRaw: String(sheet.cells[key].raw ?? ''),
                newRaw: String(sheet.cells[key].raw ?? ''),
                styleChanged: true,
              });
            }
          }
        }
      } else if (op === 'clear_range') {
        const rng = parseRange(act.range);
        if (!rng) return;
        for (let r = rng.r1; r <= rng.r2; r++) {
          for (let c = rng.c1; c <= rng.c2; c++) {
            const key = `${r},${c}`;
            if (sheet.cells[key] && String(sheet.cells[key].raw ?? '') !== '') {
              diffs.push({
                sheetName: sheet.name,
                a1: `${colToLetter(c)}${r + 1}`,
                r,
                c,
                oldRaw: String(sheet.cells[key].raw),
                newRaw: '',
                styleChanged: false,
              });
              sheet.cells[key].raw = '';
            }
          }
        }
      } else if (op === 'sort_column') {
        const sortCol = typeof act.col === 'number' ? act.col : 0;
        const dir = act.dir === 'desc' ? 'desc' : 'asc';
        const totalIdx = detectTotalRowIndex(sheet);
        const endR = totalIdx !== null ? totalIdx - 1 : getMaxPopulatedRow(sheet);
        if (endR <= 1) return;
        const rowsData = [];
        for (let r = 1; r <= endR; r++) {
          const rowMap = {};
          let hasVal = false;
          for (let c = 0; c < sheet.cols; c++) {
            if (sheet.cells[`${r},${c}`]) {
              rowMap[c] = sheet.cells[`${r},${c}`];
              if (String(rowMap[c].raw ?? '') !== '') hasVal = true;
            }
          }
          if (hasVal) {
            const rawV = rowMap[sortCol]?.raw ?? '';
            const numV = Number(String(rawV).replace(/[,₩%]/g, ''));
            rowsData.push({
              sortVal: rawV !== '' && !Number.isNaN(numV) && !String(rawV).startsWith('=') ? numV : String(rawV),
              rowMap,
            });
          }
        }
        rowsData.sort((a, b) => {
          if (typeof a.sortVal === 'number' && typeof b.sortVal === 'number') {
            return dir === 'asc' ? a.sortVal - b.sortVal : b.sortVal - a.sortVal;
          }
          return dir === 'asc'
            ? String(a.sortVal).localeCompare(String(b.sortVal), 'ko')
            : String(b.sortVal).localeCompare(String(a.sortVal), 'ko');
        });
        const newCells = {};
        Object.keys(sheet.cells).forEach((k) => {
          const [r] = k.split(',').map(Number);
          if (r === 0 || r > endR) newCells[k] = sheet.cells[k];
        });
        rowsData.forEach((item, idx) => {
          const targetR = idx + 1;
          Object.keys(item.rowMap).forEach((c) => {
            newCells[`${targetR},${c}`] = item.rowMap[c];
          });
        });
        sheet.cells = newCells;
        diffs.push({
          sheetName: sheet.name,
          a1: `${colToLetter(sortCol)}2:${colToLetter(sortCol)}${endR + 1}`,
          r: 1,
          c: sortCol,
          oldRaw: '(정렬 전)',
          newRaw: `${colToLetter(sortCol)}열 ${dir === 'desc' ? '내림차순' : '오름차순'} 정렬`,
          styleChanged: false,
        });
      }
    });

    return { sheets, activeSheetIdx: activeIdx, diffs };
  }

  const ExcelAIUtils = {
    colToLetter,
    letterToCol,
    parseA1,
    parseRange,
    getMaxPopulatedRow,
    detectTotalRowIndex,
    getNextEmptyRow,
    shiftFormulaReferences,
    translateFormulaRow,
    applyActionsToSheets,
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = { ExcelAIUtils };
  }
  root.ExcelAIUtils = ExcelAIUtils;

  if (typeof document === 'undefined' || typeof window === 'undefined') {
    return;
  }

  /* ==================== 2. MONOCHROME SVG ICON REGISTRY ==================== */
  const ICON_PATHS = {
    sparkles: [
      'M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z',
      'M19 3v3',
      'M20.5 4.5h-3',
    ],
    camera: [
      'M14.5 4h-5L7 7H4a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V9a2 2 0 0 0-2-2h-3l-2.5-3z',
      'M12 16a3 3 0 1 0 0-6 3 3 0 0 0 0 6z',
    ],
    mic: [
      'M12 2a3 3 0 0 0-3 3v7a3 3 0 0 0 6 0V5a3 3 0 0 0-3-3z',
      'M19 10v2a7 7 0 0 1-14 0v-2',
      'M12 19v3',
    ],
    clipboard: [
      'M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2',
      'M9 2h6a1 1 0 0 1 1 1v2a1 1 0 0 1-1 1H9a1 1 0 0 1-1-1V3a1 1 0 0 1 1-1z',
    ],
    arrowUp: ['M12 19V5', 'M5 12l7-7 7 7'],
    chevronUp: ['M18 15l-6-6-6 6'],
    chevronDown: ['M6 9l6 6 6-6'],
    rotateCcw: ['M3 12a9 9 0 1 0 3-6.7L3 8', 'M3 3v5h5'],
    x: ['M18 6L6 18', 'M6 6l12 12'],
    check: ['M20 6L9 17l-5-5'],
    cloud: ['M17.5 19H9a7 7 0 1 1 6.71-9h1.79a4.5 4.5 0 1 1 0 9z'],
    sliders: [
      'M4 21v-7', 'M4 10V3', 'M12 21v-9', 'M12 8V3', 'M20 21v-5', 'M20 12V3',
      'M1 14h6', 'M9 8h6', 'M17 16h6',
    ],
    plus: ['M12 5v14', 'M5 12h14'],
    undo: ['M9 14L4 9l5-5', 'M20 20v-7a4 4 0 0 0-4-4H4'],
    redo: ['M15 14l5-5-5-5', 'M4 20v-7a4 4 0 0 1 4-4h12'],
    download: ['M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4', 'M7 10l5 5 5-5', 'M12 15V3'],
    crosshair: [
      'M12 22a10 10 0 1 0 0-20 10 10 0 0 0 0 20z',
      'M22 12h-4', 'M6 12H2', 'M12 6V2', 'M12 22v-4',
    ],
    bold: ['M6 4h8a4 4 0 0 1 0 8H6z', 'M6 12h9a4 4 0 0 1 0 8H6z'],
    italic: ['M19 4h-9', 'M14 20H5', 'M15 4L9 20'],
    underline: ['M6 3v7a6 6 0 0 0 12 0V3', 'M4 21h16'],
    grid: ['M3 3h18v18H3z', 'M3 9h18', 'M3 15h18', 'M9 3v18', 'M15 3v18'],
    alignLeft: ['M17 10H3', 'M21 6H3', 'M21 14H3', 'M17 18H3'],
    alignCenter: ['M18 10H6', 'M21 6H3', 'M21 14H3', 'M18 18H6'],
    alignRight: ['M21 10H7', 'M21 6H3', 'M21 14H3', 'M21 18H7'],
    sortAsc: ['M3 6h7', 'M3 12h5', 'M3 18h3', 'M17 4v16', 'M14 17l3 3 3-3'],
    folderOpen: ['M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z'],
    filePlus: ['M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z', 'M14 2v6h6', 'M12 18v-6', 'M9 15h6'],
    rowPlus: ['M3 6h18', 'M3 12h12', 'M3 18h12', 'M19 11v6', 'M16 14h6'],
    rowMinus: ['M3 6h18', 'M3 12h12', 'M3 18h12', 'M16 14h6'],
    eraser: ['M20 20H7L3 16c-.8-.8-.8-2 0-2.8L13.8 2.4c.8-.8 2-.8 2.8 0l5 5c.8.8.8 2 0 2.8L12 20'],
    lock: ['M5 11h14v10H5z', 'M8 11V7a4 4 0 0 1 8 0v4'],
    layers: ['M12 2L2 7l10 5 10-5-10-5z', 'M2 17l10 5 10-5', 'M2 12l10 5 10-5'],
    panelTop: ['M3 3h18v18H3z', 'M3 9h18'],
    table: ['M3 5h18v14H3z', 'M3 10h18', 'M10 10v9'],
    edit: ['M12 20h9', 'M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z'],
    highlight: ['M9 11l-6 6v3h9l3-3', 'M22 12l-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4'],
    trash: ['M3 6h18', 'M8 6V4h8v2', 'M19 6l-1 14H6L5 6'],
    copy: ['M9 9h11v11H9z', 'M5 15H4a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1h10a1 1 0 0 1 1 1v1'],
    scissors: ['M6 6a3 3 0 1 0 0 6 3 3 0 0 0 0-6z', 'M6 12a3 3 0 1 0 0 6 3 3 0 0 0 0-6z', 'M20 4L8.12 15.88', 'M14.47 14.48L20 20', 'M8.12 8.12L12 12'],
    colPlus: ['M4 3h6v18H4z', 'M14 12h6', 'M17 9v6'],
    calendar: ['M3 5h18v16H3z', 'M16 3v4', 'M8 3v4', 'M3 10h18'],
    sigma: ['M18 4H6l6 8-6 8h12'],
    wrapText: ['M3 6h18', 'M3 12h15a3 3 0 1 1 0 6h-4', 'M16 16l-2 2 2 2', 'M3 18h7'],
    sortDesc: ['M3 6h10', 'M3 12h7', 'M3 18h4', 'M17 20V4', 'M14 7l3-3 3 3'],
    fileText: ['M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z', 'M14 2v6h6', 'M8 13h8', 'M8 17h6'],
    sheetPlus: ['M4 4h16v12H4z', 'M4 9h16', 'M12 20h8', 'M16 16v8'],
    listBullet: ['M8 6h13', 'M8 12h13', 'M8 18h13', 'M3 6h.01', 'M3 12h.01', 'M3 18h.01'],
    listNumber: ['M10 6h11', 'M10 12h11', 'M10 18h11', 'M4 6h1v4', 'M4 10h2', 'M6 18H4c0-1 2-2 2-3s-1-1.5-2-1'],
    indent: ['M3 6h18', 'M9 12h12', 'M3 18h18', 'M3 9l4 3-4 3'],
    outdent: ['M3 6h18', 'M9 12h12', 'M3 18h18', 'M7 9l-4 3 4 3'],
    strike: ['M16 4H9a3 3 0 0 0-2.83 4', 'M14 12a4 4 0 0 1 0 8H6', 'M4 12h16'],
    image: ['M3 3h18v18H3z', 'M8.5 10a1.5 1.5 0 1 0 0-3 1.5 1.5 0 0 0 0 3z', 'M21 15l-5-5L5 21'],
    box: ['M3 3h18v18H3z'],
    play: ['M6 4l14 8-14 8V4z'],
    minus: ['M5 12h14'],
    type: ['M4 7V4h16v3', 'M9 20h6', 'M12 4v16'],
    alignJustify: ['M3 6h18', 'M3 12h18', 'M3 18h18'],
    printer: ['M6 9V2h12v7', 'M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2', 'M6 14h12v8H6z'],
    copyPlus: ['M8 8h12v12H8z', 'M4 16V4h12', 'M14 11v6', 'M11 14h6'],
    circle: ['M12 22a10 10 0 1 0 0-20 10 10 0 0 0 0 20z'],
    arrowRight: ['M5 12h14', 'M13 6l6 6-6 6'],
    arrowDown: ['M12 5v14', 'M5 12l7 7 7-7'],
    barChart: ['M4 20h16', 'M7 16v-6', 'M12 16V6', 'M17 16v-9'],
    pageBreak: ['M4 12h4', 'M10 12h4', 'M16 12h4', 'M6 4h12v4H6z', 'M6 16h12v4H6z'],
  };

  function svgIcon(name, size = 18, strokeWidth = 1.85) {
    const ns = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(ns, 'svg');
    svg.setAttribute('class', 'ui-svg');
    svg.setAttribute('width', String(size));
    svg.setAttribute('height', String(size));
    svg.setAttribute('viewBox', '0 0 24 24');
    svg.setAttribute('fill', 'none');
    svg.setAttribute('stroke', 'currentColor');
    svg.setAttribute('stroke-width', String(strokeWidth));
    svg.setAttribute('stroke-linecap', 'round');
    svg.setAttribute('stroke-linejoin', 'round');
    svg.setAttribute('aria-hidden', 'true');
    const paths = ICON_PATHS[name] || ICON_PATHS.sparkles;
    paths.forEach((d) => {
      const p = document.createElementNS(ns, 'path');
      p.setAttribute('d', d);
      svg.appendChild(p);
    });
    return svg;
  }

  /* ==================== 3. VIEWPORT & DOCK HEIGHT SYNC ==================== */
  function syncViewportMetrics() {
    const rootEl = document.documentElement;
    if (window.visualViewport) {
      rootEl.style.setProperty('--vvh', `${Math.round(window.visualViewport.height)}px`);
    }
    const dock = document.getElementById('officeAiDock');
    if (dock && dock.offsetHeight > 0) {
      rootEl.style.setProperty('--dock-h', `${Math.round(dock.offsetHeight)}px`);
    }
  }

  /* ==================== 4. EXCEL UNDO / REDO MANAGER ==================== */
  const ExcelUndoManager = {
    undoStack: [],
    redoStack: [],
    maxDepth: 40,
    isBatching: false,
    _snapshot() {
      if (typeof excelSheets === 'undefined') return null;
      return JSON.stringify({
        excelSheets,
        activeSheetIdx: typeof activeSheetIdx !== 'undefined' ? activeSheetIdx : 0,
        selectedRow: typeof selectedRow !== 'undefined' ? selectedRow : 0,
        selectedCol: typeof selectedCol !== 'undefined' ? selectedCol : 0,
      });
    },
    pushSnapshot() {
      const snap = this._snapshot();
      if (!snap) return;
      if (this.undoStack.length && this.undoStack[this.undoStack.length - 1] === snap) return;
      this.undoStack.push(snap);
      if (this.undoStack.length > this.maxDepth) this.undoStack.shift();
      this.redoStack = [];
    },
    beginBatch() {
      if (!this.isBatching) {
        this.pushSnapshot();
        this.isBatching = true;
      }
    },
    endBatch() {
      this.isBatching = false;
    },
    canUndo() {
      return this.undoStack.length > 0;
    },
    canRedo() {
      return this.redoStack.length > 0;
    },
    _restore(snapStr) {
      const data = JSON.parse(snapStr);
      excelSheets = data.excelSheets;
      activeSheetIdx = Math.max(0, Math.min(excelSheets.length - 1, data.activeSheetIdx || 0));
      selectedRow = data.selectedRow || 0;
      selectedCol = data.selectedCol || 0;
      if (typeof invalidateHyperFormulaCache === 'function') invalidateHyperFormulaCache();
      if (typeof saveExcelState === 'function') saveExcelState();
      if (typeof renderExcelWorkspace === 'function') renderExcelWorkspace();
    },
    undo() {
      if (!this.undoStack.length) {
        if (typeof showToast === 'function') showToast('실행 취소할 내역이 없습니다.');
        return false;
      }
      const cur = this._snapshot();
      if (cur) this.redoStack.push(cur);
      const prev = this.undoStack.pop();
      this._restore(prev);
      if (typeof showToast === 'function') showToast('실행 취소했습니다.');
      return true;
    },
    redo() {
      if (!this.redoStack.length) {
        if (typeof showToast === 'function') showToast('다시 실행할 내역이 없습니다.');
        return false;
      }
      const cur = this._snapshot();
      if (cur) this.undoStack.push(cur);
      const next = this.redoStack.pop();
      this._restore(next);
      if (typeof showToast === 'function') showToast('다시 실행했습니다.');
      return true;
    },
  };
  window.ExcelUndoManager = ExcelUndoManager;

  /* ==================== 5. HOME SERVER API & CLOUD SYNC ==================== */
  const CLOUD_KEYS = {
    VAULT_PATH: 'newt_office_vault_path',
    AUTO_SYNC: 'newt_office_cloud_autosync',
    HUB_URL: 'newt_office_hub_url',
    TOKEN: 'assistant_token',
  };

  function showToastWithUndo(message) {
    const toast = document.getElementById('officeToast');
    if (!toast) return;
    toast.textContent = '';
    const span = document.createElement('span');
    span.textContent = message;
    toast.appendChild(span);
    if (ExcelUndoManager.canUndo()) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'toast-undo-btn';
      btn.textContent = '되돌리기';
      btn.addEventListener('click', () => {
        ExcelUndoManager.undo();
        toast.classList.add('hidden');
      });
      toast.appendChild(btn);
    }
    toast.classList.remove('hidden');
    clearTimeout(window.__officeToastUndoTimer);
    window.__officeToastUndoTimer = setTimeout(() => {
      toast.classList.add('hidden');
    }, 4000);
  }

  let deferredInstallPrompt = null;
  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferredInstallPrompt = e;
    const installBtn = document.getElementById('pwaInstallBtn');
    if (installBtn) installBtn.style.display = 'inline-flex';
  });

  const CLOUD_MODE_META = {
    excel: { key: 'excel', letter: 'X', label: 'Excel', saveLabel: 'Excel 저장' },
    word: { key: 'word', letter: 'W', label: 'Word', saveLabel: 'Word 저장' },
    ppt: { key: 'ppt', letter: 'P', label: 'PPT', saveLabel: 'PPT 저장' },
    draft: { key: 'draft', letter: '기', label: '기안', saveLabel: '기안 저장' },
    pdf: { key: 'pdf', letter: 'PDF', label: 'PDF', saveLabel: 'PDF 저장' },
    slides: { key: 'slides', letter: 'H', label: 'SLIDES', saveLabel: 'HTML 저장' },
  };
  function getCloudModeMeta(mode) {
    return CLOUD_MODE_META[String(mode || 'excel').toLowerCase()] || CLOUD_MODE_META.excel;
  }

  const OfficeHubAPI = {
    _pinResolvers: [],
    _autoSaveTimer: null,
    activeFilter: 'all',
    _cachedFiles: [],
    _vaultUrl: 'https://files.chemplantstudio.com',
    _vaultFolder: 'Documents/NewtOffice',
    getBaseUrl() {
      if (window.location.pathname.startsWith('/office')) return '';
      return (localStorage.getItem(CLOUD_KEYS.HUB_URL) || 'https://hub.chemplantstudio.com').replace(/\/+$/, '');
    },
    getToken() {
      return localStorage.getItem(CLOUD_KEYS.TOKEN) || '';
    },
    setToken(tok) {
      if (tok) localStorage.setItem(CLOUD_KEYS.TOKEN, tok);
      else localStorage.removeItem(CLOUD_KEYS.TOKEN);
    },
    getVaultPath() {
      return localStorage.getItem(CLOUD_KEYS.VAULT_PATH) || '';
    },
    setVaultPath(path) {
      if (path) localStorage.setItem(CLOUD_KEYS.VAULT_PATH, path);
      else localStorage.removeItem(CLOUD_KEYS.VAULT_PATH);
    },
    // Backwards-compatible aliases used by createNewDocument()
    getDocId() {
      return this.getVaultPath();
    },
    setDocId(id) {
      this.setVaultPath(id);
    },
    isAutoSync() {
      return localStorage.getItem(CLOUD_KEYS.AUTO_SYNC) === '1';
    },
    setAutoSync(flag) {
      localStorage.setItem(CLOUD_KEYS.AUTO_SYNC, flag ? '1' : '0');
    },
    requestPinLogin() {
      openOverlay('officePinModal');
      return new Promise((resolve, reject) => {
        this._pinResolvers.push({ resolve, reject });
        setTimeout(() => document.getElementById('officePinInput')?.focus(), 80);
      });
    },
    async submitPin(pin) {
      const errEl = document.getElementById('officePinError');
      if (errEl) errEl.textContent = '';
      const res = await fetch(`${this.getBaseUrl()}/api/auth/login`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ pin }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || !data.token) {
        if (errEl) errEl.textContent = data.detail || '비밀번호가 올바르지 않습니다.';
        return false;
      }
      this.setToken(data.token);
      closeOverlay('officePinModal');
      const waiters = this._pinResolvers.splice(0);
      waiters.forEach((w) => w.resolve(data.token));
      return true;
    },
    cancelPin() {
      closeOverlay('officePinModal');
      const waiters = this._pinResolvers.splice(0);
      waiters.forEach((w) => w.reject(new Error('로그인이 취소되었습니다.')));
    },
    async apiFetch(path, options = {}, retried = false) {
      let token = this.getToken();
      if (!token && !retried) {
        token = await this.requestPinLogin();
      }
      const headers = Object.assign({}, options.headers || {});
      if (token) headers['Authorization'] = `Bearer ${token}`;
      if (options.body && !headers['Content-Type']) {
        headers['Content-Type'] = 'application/json';
      }
      const res = await fetch(`${this.getBaseUrl()}${path}`, Object.assign({}, options, { headers }));
      if (res.status === 401 && !retried) {
        this.setToken('');
        await this.requestPinLogin();
        return this.apiFetch(path, options, true);
      }
      return res;
    },
    setCloudBtnState(state, label) {
      const btn = document.getElementById('cloudSyncBtn');
      if (!btn) return;
      btn.classList.remove('synced', 'syncing', 'error');
      if (state) btn.classList.add(state);
      const lbl = btn.querySelector('.btn-label');
      if (lbl) lbl.textContent = label || '클라우드';
      btn.setAttribute('title', `개인 클라우드 (${label || '대기'})`);
    },
    async saveCurrentDoc(silent = false) {
      try {
        this.setCloudBtnState('syncing', '저장중');
        const mode = typeof currentMode !== 'undefined' ? currentMode : 'excel';
        const titleEl = document.getElementById('docTitleInput');
        const wordEl = document.getElementById('wordPageEditor');
        let wordHtml = typeof window.getCleanWordHtml === 'function'
          ? window.getCleanWordHtml()
          : (wordEl ? wordEl.innerHTML : '');
        if (mode === 'draft' && window.NewtDraftPlanner && typeof window.NewtDraftPlanner.buildExportDocumentBody === 'function') {
          wordHtml = window.NewtDraftPlanner.buildExportDocumentBody('both');
        } else if (mode === 'slides' && window.NewtHtmlSlides && typeof window.NewtHtmlSlides.getStandaloneHtml === 'function') {
          wordHtml = window.NewtHtmlSlides.getStandaloneHtml();
        }
        let pptxBase64 = null;
        if (mode === 'ppt' && typeof window.buildPptxBase64 === 'function') {
          try { pptxBase64 = await window.buildPptxBase64(); } catch (_) {}
        }
        let pdfBase64 = null;
        if (mode === 'pdf' && window.NewtPdfStudio && typeof window.NewtPdfStudio.getBakedPdfBase64 === 'function') {
          pdfBase64 = await window.NewtPdfStudio.getBakedPdfBase64();
          if (!pdfBase64) throw new Error('저장할 PDF 문서가 열려 있지 않습니다.');
        }
        const payload = {
          title: (titleEl?.value || '문서1').trim() || '문서1',
          mode,
          target_path: this.getVaultPath() || null,
          excel_sheets: typeof excelSheets !== 'undefined' ? excelSheets : [],
          word_html: wordHtml,
          ppt_deck: typeof pptDeck !== 'undefined' ? pptDeck : [],
          pptx_base64: pptxBase64,
          pdf_base64: pdfBase64,
        };
        const res = await this.apiFetch('/api/office/vault/save', {
          method: 'POST',
          body: JSON.stringify(payload),
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok || !data.file) {
          throw new Error(data.detail || `HTTP ${res.status}`);
        }
        this.setVaultPath(data.file.path);
        this.setCloudBtnState('synced', '저장됨');
        if (!silent && typeof showToast === 'function') {
          showToast(`개인 클라우드 저장 완료 (${data.file.name})`);
        }
        return data.file;
      } catch (err) {
        this.setCloudBtnState('error', '오류');
        if (!silent && typeof showToast === 'function') {
          showToast(`저장 실패: ${err.message}`);
        }
        return null;
      }
    },
    async saveAsNewDoc() {
      const oldPath = this.getVaultPath();
      this.setVaultPath('');
      const saved = await this.saveCurrentDoc(false);
      if (!saved && oldPath) this.setVaultPath(oldPath);
      if (saved) await this.renderDocsModal();
    },
    async loadDoc(relPath) {
      const name = String(relPath || '').split('/').pop() || '문서';
      await this.openVaultFile(relPath, name);
    },
    async deleteDoc(relPath) {
      const name = String(relPath || '').split('/').pop() || '문서';
      await this.deleteVaultFile(relPath, name);
    },
    formatBytes(n) {
      const size = Number(n) || 0;
      if (size < 1024) return `${size} B`;
      if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
      return `${(size / (1024 * 1024)).toFixed(1)} MB`;
    },
    async openVaultFile(relPath, fileName) {
      try {
        const res = await this.apiFetch(`/api/office/vault/file?path=${encodeURIComponent(relPath)}`);
        if (!res.ok) {
          const errData = await res.json().catch(() => ({}));
          throw new Error(errData.detail || `HTTP ${res.status}`);
        }
        const blob = await res.blob();
        const file = new File([blob], fileName, { type: blob.type || 'application/octet-stream' });
        if (typeof window.openOfficeFile === 'function') {
          await window.openOfficeFile(file);
        }
        this.setVaultPath(relPath);
        this.setCloudBtnState('synced', '연결됨');
        closeOverlay('cloudDocsModal');
        const ext = (fileName.split('.').pop() || '').toLowerCase();
        const mKey = ['xlsx', 'xls', 'csv'].includes(ext) ? 'excel' : ext === 'pptx' ? 'ppt' : ext === 'pdf' ? 'pdf' : ext === 'json' ? 'draft' : 'word';
        if (typeof showToast === 'function') {
          showToast(`[${getCloudModeMeta(mKey).label}] '${fileName}' 열기 완료`);
        }
      } catch (err) {
        if (typeof showToast === 'function') showToast(`개인 클라우드 열기 실패: ${err.message}`);
      }
    },
    async deleteVaultFile(relPath, fileName) {
      if (!confirm(`'${fileName}' 파일을 개인 클라우드에서 삭제할까요?`)) return;
      try {
        const res = await this.apiFetch(`/api/office/vault/file?path=${encodeURIComponent(relPath)}`, { method: 'DELETE' });
        if (!res.ok) {
          const errData = await res.json().catch(() => ({}));
          throw new Error(errData.detail || `HTTP ${res.status}`);
        }
        if (this.getVaultPath() === relPath) {
          this.setVaultPath('');
          this.setCloudBtnState('', '클라우드');
        }
        await this.renderDocsModal();
        if (typeof showToast === 'function') showToast(`'${fileName}' 파일을 삭제했습니다.`);
      } catch (err) {
        if (typeof showToast === 'function') showToast(`삭제 실패: ${err.message}`);
      }
    },
    renderDocFilterBar() {
      const bar = document.getElementById('cloudDocFilterBar');
      if (!bar) return;
      bar.textContent = '';
      const items = this._cachedFiles || [];
      const counts = { all: items.length, excel: 0, word: 0, ppt: 0, pdf: 0, slides: 0 };
      items.forEach((d) => {
        const k = getCloudModeMeta(d.mode).key;
        if (counts[k] !== undefined) counts[k] += 1;
      });
      const tabs = [
        { key: 'all', label: `전체 (${counts.all})` },
        { key: 'excel', label: `Excel (${counts.excel})` },
        { key: 'word', label: `Word (${counts.word})` },
        { key: 'ppt', label: `PPT (${counts.ppt})` },
        { key: 'pdf', label: `PDF (${counts.pdf})` },
        { key: 'slides', label: `HTML (${counts.slides})` },
      ];
      tabs.forEach((t) => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.role = 'tab';
        btn.className = `cloud-filter-pill mode-${t.key}${this.activeFilter === t.key ? ' active' : ''}`;
        btn.setAttribute('aria-selected', this.activeFilter === t.key ? 'true' : 'false');
        btn.textContent = t.label;
        btn.addEventListener('click', () => {
          this.activeFilter = t.key;
          this.renderDocFilterBar();
          this.renderDocItems();
        });
        bar.appendChild(btn);
      });
    },
    renderDocItems() {
      const listEl = document.getElementById('cloudDocsList');
      if (!listEl) return;
      listEl.textContent = '';
      const allFiles = this._cachedFiles || [];
      const filtered = this.activeFilter === 'all'
        ? allFiles
        : allFiles.filter((f) => getCloudModeMeta(f.mode).key === this.activeFilter);
      if (!filtered.length) {
        const empty = document.createElement('div');
        empty.style.cssText = 'padding:18px;text-align:center;color:#7b8880;font-size:13px;';
        empty.textContent = this.activeFilter === 'all'
          ? '개인 클라우드에 저장된 오피스 문서가 없습니다.'
          : `개인 클라우드에 ${getCloudModeMeta(this.activeFilter).label} 문서가 없습니다.`;
        listEl.appendChild(empty);
        return;
      }
      const activePath = this.getVaultPath();
      filtered.forEach((file) => {
        const m = getCloudModeMeta(file.mode);
        const row = document.createElement('div');
        row.className = `cloud-doc-item mode-${m.key}${file.path === activePath ? ' active' : ''}`;

        const iconTile = document.createElement('div');
        iconTile.className = `cloud-doc-icon mode-${m.key}`;
        iconTile.setAttribute('aria-hidden', 'true');
        iconTile.textContent = m.letter;

        const meta = document.createElement('div');
        meta.className = 'cloud-doc-meta';
        const strong = document.createElement('strong');
        strong.textContent = file.name;

        const sub = document.createElement('div');
        sub.className = 'cloud-doc-sub';
        const pill = document.createElement('span');
        pill.className = `cloud-mode-pill mode-${m.key}`;
        pill.textContent = m.label;
        const info = document.createElement('span');
        info.className = 'cloud-doc-info';
        const shortDt = String(file.updated_at || '').replace('T', ' ').slice(5, 16);
        info.textContent = `${file.folder} · ${this.formatBytes(file.size)} · ${shortDt}`;
        sub.appendChild(pill);
        sub.appendChild(info);

        meta.appendChild(strong);
        meta.appendChild(sub);

        const actions = document.createElement('div');
        actions.className = 'cloud-doc-actions';
        const loadBtn = document.createElement('button');
        loadBtn.type = 'button';
        loadBtn.className = `cloud-mini-btn load mode-${m.key}`;
        loadBtn.textContent = '열기';
        loadBtn.addEventListener('click', () => this.openVaultFile(file.path, file.name));
        const delBtn = document.createElement('button');
        delBtn.type = 'button';
        delBtn.className = 'cloud-mini-btn del del-icon';
        delBtn.title = '삭제';
        delBtn.setAttribute('aria-label', '삭제');
        delBtn.appendChild(svgIcon('trash', 14));
        delBtn.addEventListener('click', () => this.deleteVaultFile(file.path, file.name));
        actions.appendChild(loadBtn);
        actions.appendChild(delBtn);

        row.appendChild(iconTile);
        row.appendChild(meta);
        row.appendChild(actions);
        listEl.appendChild(row);
      });
    },
    async renderDocsModal() {
      const statusEl = document.getElementById('cloudHealthText');
      const listEl = document.getElementById('cloudDocsList');
      const saveLbl = document.getElementById('cloudSaveModeLabel');
      const folderEl = document.getElementById('cloudVaultFolderText');
      const linkEl = document.getElementById('cloudVaultOpenLink');
      const autoCb = document.getElementById('cloudAutoSyncToggle');
      if (autoCb) autoCb.checked = this.isAutoSync();
      if (saveLbl) {
        saveLbl.textContent = getCloudModeMeta(typeof currentMode !== 'undefined' ? currentMode : 'excel').saveLabel;
      }
      if (statusEl) statusEl.textContent = '개인 클라우드 연결 확인 중...';
      if (listEl) listEl.textContent = '';

      try {
        const [, vRes] = await Promise.all([
          this.apiFetch('/api/office/health').then((r) => r.json().catch(() => ({}))),
          this.apiFetch('/api/office/vault/files'),
        ]);
        const vaultData = await vRes.json().catch(() => ({ files: [] }));
        if (!vRes.ok) throw new Error(vaultData.detail || `HTTP ${vRes.status}`);
        this._cachedFiles = vaultData.files || [];
        if (vaultData.vault_url) this._vaultUrl = vaultData.vault_url;
        if (vaultData.office_folder) this._vaultFolder = vaultData.office_folder;
        if (folderEl) folderEl.textContent = `Documents 폴더 전용 (저장: ${this._vaultFolder})`;
        if (linkEl) linkEl.href = this._vaultUrl || 'https://files.chemplantstudio.com';
        if (statusEl) {
          statusEl.textContent = `연결됨 · Documents 폴더 ${this._cachedFiles.length}개 · PIN 전용`;
        }
        this.renderDocFilterBar();
        this.renderDocItems();
      } catch (err) {
        if (statusEl) statusEl.textContent = `연결 실패: ${err.message}`;
      }
    },
    scheduleAutoSync() {
      if (!this.isAutoSync() || !this.getDocId() || !this.getToken()) return;
      clearTimeout(this._autoSaveTimer);
      this._autoSaveTimer = setTimeout(() => {
        this.saveCurrentDoc(true);
      }, 3000);
    },
  };
  window.OfficeHubAPI = OfficeHubAPI;

  /* ==================== 6. 2-ROW AI COMPOSER & CHAT DRAWER ==================== */
  function resizeComposerTextarea() {
    const ta = document.getElementById('aiCmdInput');
    if (!ta) return;
    ta.style.height = 'auto';
    const nextH = Math.min(92, Math.max(24, ta.scrollHeight));
    ta.style.height = `${nextH}px`;
    syncViewportMetrics();
  }

  const OfficeAIChat = {
    engine: 'fast',
    agyConversationId: '',
    history: [],
    pendingImage: null,
    pendingPreview: null,
    recognition: null,
    isRecording: false,
    isBusy: false,

    buildSheetContext() {
      const sheet = typeof getActiveSheet === 'function' ? getActiveSheet() : null;
      if (!sheet) return {};
      const maxR = Math.min(60, Math.max(0, getMaxPopulatedRow(sheet)));
      const maxC = Math.min(20, sheet.cols || 15);
      const headers = [];
      for (let c = 0; c < maxC; c++) {
        const val = sheet.cells[`0,${c}`]?.raw ?? '';
        if (val !== '' || c < 8) headers.push(String(val));
      }
      while (headers.length > 0 && headers[headers.length - 1] === '') headers.pop();

      const previewRows = [];
      for (let r = 0; r <= maxR; r++) {
        const rowArr = [];
        let hasAny = false;
        const limitC = Math.max(headers.length, 8);
        for (let c = 0; c < Math.min(maxC, limitC); c++) {
          const raw = sheet.cells[`${r},${c}`]?.raw ?? '';
          rowArr.push(String(raw));
          if (String(raw).trim() !== '') hasAny = true;
        }
        if (hasAny || r === 0) previewRows.push({ row: r, cells: rowArr });
      }
      return {
        active_sheet_index: activeSheetIdx,
        active_sheet_name: sheet.name,
        sheet_names: (excelSheets || []).map((s) => s.name),
        selected_cell: `${colToLetter(selectedCol)}${selectedRow + 1}`,
        rows: sheet.rows,
        cols: sheet.cols,
        headers,
        next_empty_row: getNextEmptyRow(sheet),
        total_row_index: detectTotalRowIndex(sheet),
        preview_rows: previewRows,
      };
    },

    setEngine(nextEngine) {
      this.engine = nextEngine === 'agy' ? 'agy' : 'fast';
      const flashBtn = document.getElementById('aiSegFlashBtn');
      const agyBtn = document.getElementById('aiSegAgyBtn');
      const sendBtn = document.getElementById('aiSendBtn');
      const badge = document.getElementById('aiDrawerEngineBadge');
      if (this.engine === 'agy') {
        flashBtn?.classList.remove('active');
        agyBtn?.classList.add('active', 'agy');
        sendBtn?.classList.add('agy-mode');
        if (badge) {
          badge.className = 'drawer-badge agy';
          badge.textContent = 'AGY';
        }
      } else {
        flashBtn?.classList.add('active');
        agyBtn?.classList.remove('active', 'agy');
        sendBtn?.classList.remove('agy-mode');
        if (badge) {
          badge.className = 'drawer-badge';
          badge.textContent = 'Flash';
        }
      }
    },

    toggleEngine() {
      this.setEngine(this.engine === 'fast' ? 'agy' : 'fast');
    },

    toggleDrawer(forceState) {
      const drawer = document.getElementById('officeAiDrawer');
      if (!drawer) return;
      syncViewportMetrics();
      const open = typeof forceState === 'boolean' ? forceState : !drawer.classList.contains('open');
      drawer.classList.toggle('open', open);
      const toggleBtn = document.getElementById('aiDrawerToggleBtn');
      if (toggleBtn) {
        toggleBtn.textContent = '';
        toggleBtn.appendChild(svgIcon(open ? 'chevronDown' : 'chevronUp', 18));
        toggleBtn.setAttribute('aria-label', open ? '대화창 닫기' : '대화창 열기');
      }
    },

    resetConversation() {
      this.history = [];
      this.agyConversationId = '';
      this.clearPreview();
      const box = document.getElementById('aiDrawerMessages');
      if (box) {
        box.textContent = '';
        this.appendMessage(
          'assistant',
          '새 대화를 시작했습니다. 행 추가, 수식 작성, 사진 스캔, 텍스트 정리를 자유롭게 지시해 주세요.'
        );
      }
    },

    appendMessage(role, text, meta = '') {
      const box = document.getElementById('aiDrawerMessages');
      if (!box) return;
      const div = document.createElement('div');
      div.className = `ai-msg ${role}`;
      div.textContent = text;
      if (meta) {
        const m = document.createElement('div');
        m.className = 'ai-msg-meta';
        m.textContent = meta;
        div.appendChild(m);
      }
      box.appendChild(div);
      box.scrollTop = box.scrollHeight;
    },

    showTyping() {
      this.hideTyping();
      const box = document.getElementById('aiDrawerMessages');
      if (!box) return;
      const bubble = document.createElement('div');
      bubble.id = 'aiTypingBubble';
      bubble.className = 'ai-typing-bubble';
      bubble.setAttribute('aria-label', '응답 생성 중');
      for (let i = 0; i < 3; i++) {
        const d = document.createElement('span');
        d.className = 'ai-typing-dot';
        bubble.appendChild(d);
      }
      box.appendChild(bubble);
      box.scrollTop = box.scrollHeight;
    },

    hideTyping() {
      document.getElementById('aiTypingBubble')?.remove();
    },

    async handleImageFile(file) {
      if (!file) return;
      try {
        const compressed = await compressImageToDataUrl(file, 1600, 0.82);
        this.pendingImage = {
          base64: compressed.dataUrl,
          mime: 'image/jpeg',
          name: file.name || '첨부 이미지',
        };
        const strip = document.getElementById('aiAttachmentStrip');
        const thumb = document.getElementById('aiAttachThumb');
        const label = document.getElementById('aiAttachLabel');
        if (thumb) thumb.src = compressed.dataUrl;
        if (label) label.textContent = `${this.pendingImage.name} (${compressed.kb}KB)`;
        if (strip) strip.classList.add('open');
        const input = document.getElementById('aiCmdInput');
        if (input && !input.value.trim()) input.placeholder = '예: 영수증 품목을 행으로 추가 (바로 전송 가능)';
        syncViewportMetrics();
      } catch (err) {
        if (typeof showToast === 'function') showToast(`이미지 처리 실패: ${err.message}`);
      }
    },

    clearImage() {
      this.pendingImage = null;
      const strip = document.getElementById('aiAttachmentStrip');
      const fileInput = document.getElementById('aiCameraInput');
      if (strip) strip.classList.remove('open');
      if (fileInput) fileInput.value = '';
      const input = document.getElementById('aiCmdInput');
      if (input) input.placeholder = '시트에 입력하거나 수정할 내용을 말해 주세요...';
      syncViewportMetrics();
    },

    toggleVoice() {
      const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
      if (!SR) {
        if (typeof showToast === 'function') showToast('이 브라우저는 음성 인식을 지원하지 않습니다.');
        return;
      }
      const btn = document.getElementById('aiVoiceBtn');
      if (this.isRecording && this.recognition) {
        this.recognition.stop();
        return;
      }
      const rec = new SR();
      rec.lang = 'ko-KR';
      rec.interimResults = true;
      rec.continuous = false;
      const input = document.getElementById('aiCmdInput');
      const baseText = input ? input.value.trim() : '';

      const setBtnIdle = () => {
        if (!btn) return;
        btn.classList.remove('recording');
        btn.textContent = '';
        btn.appendChild(svgIcon('mic', 18));
      };
      const setBtnRecording = () => {
        if (!btn) return;
        btn.classList.add('recording');
        btn.textContent = '';
        const dot = document.createElement('span');
        dot.className = 'rec-dot';
        btn.appendChild(dot);
        const txt = document.createElement('span');
        txt.textContent = '듣는 중';
        btn.appendChild(txt);
      };

      rec.onstart = () => {
        this.isRecording = true;
        setBtnRecording();
      };
      rec.onresult = (event) => {
        let transcript = '';
        for (let i = 0; i < event.results.length; i++) {
          transcript += event.results[i][0].transcript;
        }
        if (input) {
          input.value = (baseText ? baseText + ' ' : '') + transcript.trim();
          resizeComposerTextarea();
        }
      };
      rec.onerror = (ev) => {
        if (ev.error !== 'no-speech' && typeof showToast === 'function') {
          showToast(`음성 인식 오류: ${ev.error}`);
        }
      };
      rec.onend = () => {
        this.isRecording = false;
        setBtnIdle();
        if (input && input.value.trim()) input.focus();
      };
      this.recognition = rec;
      try {
        rec.start();
      } catch (_) {
        this.isRecording = false;
        setBtnIdle();
      }
    },

    highlightPreviewCells(diffs) {
      document.querySelectorAll('.ai-preview-cell').forEach((el) => el.classList.remove('ai-preview-cell'));
      const activeName = excelSheets[activeSheetIdx]?.name;
      (diffs || []).forEach((d) => {
        if (d.sheetName && activeName && d.sheetName !== activeName) return;
        const td = document.querySelector(`td.excel-cell[data-r="${d.r}"][data-c="${d.c}"]`);
        if (td) td.classList.add('ai-preview-cell');
      });
    },

    showPreview(previewObj, summary) {
      this.pendingPreview = previewObj;
      const card = document.getElementById('aiPreviewCard');
      const title = document.getElementById('aiPreviewTitle');
      const list = document.getElementById('aiPreviewDiffs');
      if (!card || !list) return;
      title.textContent = '';
      const countBadge = document.createElement('span');
      countBadge.className = 'ai-preview-count';
      countBadge.textContent = `${previewObj.diffs.length}건 변경 예정`;
      title.appendChild(countBadge);
      if (summary) {
        const sSpan = document.createElement('span');
        sSpan.textContent = summary;
        title.appendChild(sSpan);
      }

      list.textContent = '';
      const shown = previewObj.diffs.slice(0, 10);
      shown.forEach((d) => {
        const row = document.createElement('div');
        row.className = 'ai-diff-row';
        const addr = document.createElement('span');
        addr.className = 'ai-diff-addr';
        addr.textContent = d.sheetName !== excelSheets[activeSheetIdx]?.name ? `${d.sheetName}!${d.a1}` : d.a1;
        row.appendChild(addr);

        if (d.oldRaw !== d.newRaw) {
          if (d.oldRaw) {
            const oldSpan = document.createElement('span');
            oldSpan.className = 'ai-diff-old';
            oldSpan.textContent = d.oldRaw;
            row.appendChild(oldSpan);
            const arrow = document.createElement('span');
            arrow.textContent = '→';
            row.appendChild(arrow);
          }
          const newSpan = document.createElement('span');
          newSpan.className = 'ai-diff-new';
          newSpan.textContent = d.newRaw || '(비움)';
          row.appendChild(newSpan);
        } else if (d.styleChanged) {
          const stSpan = document.createElement('span');
          stSpan.className = 'ai-diff-new';
          stSpan.textContent = '서식 변경';
          row.appendChild(stSpan);
        }
        list.appendChild(row);
      });
      if (previewObj.diffs.length > 10) {
        const more = document.createElement('div');
        more.style.cssText = 'font-size:11.5px;color:#526058;padding:2px 4px;';
        more.textContent = `외 ${previewObj.diffs.length - 10}건 더 있음`;
        list.appendChild(more);
      }

      card.classList.add('open');
      this.highlightPreviewCells(previewObj.diffs);
      syncViewportMetrics();
      const first = previewObj.diffs[0];
      if (first) {
        const td = document.querySelector(`td.excel-cell[data-r="${first.r}"][data-c="${first.c}"]`);
        if (td) td.scrollIntoView({ block: 'center', inline: 'nearest', behavior: 'smooth' });
      }
    },

    clearPreview() {
      this.pendingPreview = null;
      document.getElementById('aiPreviewCard')?.classList.remove('open');
      document.querySelectorAll('.ai-preview-cell').forEach((el) => el.classList.remove('ai-preview-cell'));
      syncViewportMetrics();
    },

    applyPendingPreview() {
      if (!this.pendingPreview) return;
      const pv = this.pendingPreview;
      ExcelUndoManager.beginBatch();
      try {
        excelSheets = pv.sheets;
        activeSheetIdx = pv.activeSheetIdx;
        if (typeof invalidateHyperFormulaCache === 'function') invalidateHyperFormulaCache();
        if (typeof saveExcelState === 'function') saveExcelState();
        if (typeof renderExcelWorkspace === 'function') renderExcelWorkspace();
      } finally {
        ExcelUndoManager.endBatch();
      }
      const activeName = excelSheets[activeSheetIdx]?.name;
      pv.diffs.forEach((d) => {
        if (d.sheetName && activeName && d.sheetName !== activeName) return;
        const td = document.querySelector(`td.excel-cell[data-r="${d.r}"][data-c="${d.c}"]`);
        if (td) {
          td.classList.add('ai-applied-flash');
          setTimeout(() => td.classList.remove('ai-applied-flash'), 1200);
        }
      });
      this.clearPreview();
      showToastWithUndo(`변경 ${pv.diffs.length}건 적용 완료`);
    },

    async send(customPrompt = null, forcedEngine = null) {
      if (this.isBusy) return;
      const input = document.getElementById('aiCmdInput');
      const rawPrompt = customPrompt !== null ? customPrompt : (input ? input.value.trim() : '');
      const img = this.pendingImage;
      if (!rawPrompt && !img) return;

      const useEngine = forcedEngine || this.engine;
      this.isBusy = true;
      const sendBtn = document.getElementById('aiSendBtn');
      if (sendBtn) sendBtn.disabled = true;

      const displayPrompt = img ? `[사진] ${rawPrompt || '이미지 표 추출'}` : rawPrompt;
      this.appendMessage('user', displayPrompt, useEngine === 'agy' ? 'AGY' : 'Flash');
      this.showTyping();
      this.toggleDrawer(true);
      if (customPrompt === null && input) {
        input.value = '';
        resizeComposerTextarea();
      }

      try {
        const res = await OfficeHubAPI.apiFetch('/api/office/ai-command', {
          method: 'POST',
          body: JSON.stringify({
            prompt: rawPrompt || '첨부한 이미지를 분석해서 현재 시트 열 구조에 맞게 행을 추가해 주세요.',
            engine: useEngine,
            mode: typeof currentMode !== 'undefined' ? currentMode : 'excel',
            sheet_context: this.buildSheetContext(),
            image_base64: img ? img.base64 : null,
            image_mime: img ? img.mime : 'image/jpeg',
            conversation_id: useEngine === 'agy' ? (this.agyConversationId || null) : null,
            history: this.history.slice(-6),
          }),
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok || !data.ok) {
          throw new Error(data.error || data.detail || `HTTP ${res.status}`);
        }
        this.hideTyping();
        if (img) this.clearImage();
        if (useEngine === 'agy' && data.conversation_id) {
          this.agyConversationId = data.conversation_id;
        }
        const replyText = data.reply || '처리를 완료했습니다.';
        const secs = data.duration_ms ? `${(data.duration_ms / 1000).toFixed(1)}s` : '';
        this.appendMessage('assistant', replyText, `${data.engine === 'agy' ? 'AGY' : 'Flash'} ${secs}`.trim());
        this.history.push({ role: 'user', text: displayPrompt });
        this.history.push({ role: 'assistant', text: replyText });

        if (Array.isArray(data.actions) && data.actions.length > 0) {
          const preview = applyActionsToSheets(excelSheets, activeSheetIdx, data.actions);
          if (preview.diffs.length > 0 || preview.sheets.length !== excelSheets.length || preview.activeSheetIdx !== activeSheetIdx) {
            this.showPreview(preview, data.summary || '');
          }
        }
      } catch (err) {
        this.hideTyping();
        this.appendMessage('error', `오류: ${err.message}`);
      } finally {
        this.isBusy = false;
        if (sendBtn) sendBtn.disabled = false;
      }
    },
  };
  window.OfficeAIChat = OfficeAIChat;

  function compressImageToDataUrl(file, maxDim, quality) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('파일을 읽지 못했습니다.'));
      reader.onload = () => {
        const img = new Image();
        img.onerror = () => reject(new Error('이미지 디코딩에 실패했습니다.'));
        img.onload = () => {
          let w = img.width;
          let h = img.height;
          if (w > maxDim || h > maxDim) {
            if (w >= h) {
              h = Math.round((h * maxDim) / w);
              w = maxDim;
            } else {
              w = Math.round((w * maxDim) / h);
              h = maxDim;
            }
          }
          const canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, w, h);
          const dataUrl = canvas.toDataURL('image/jpeg', quality);
          const kb = Math.round((dataUrl.length * 0.75) / 1024);
          resolve({ dataUrl, kb });
        };
        img.src = reader.result;
      };
      reader.readAsDataURL(file);
    });
  }

  /* ==================== 7. CARD ROW INPUT FORM (FORM VIEW) ==================== */
  const OfficeRowForm = {
    mode: 'add',
    fieldsMeta: [],
    open(mode = 'add') {
      if (currentMode !== 'excel') return;
      this.mode = mode;
      this.render();
      openOverlay('officeRowFormModal');
    },
    inferColumnMeta(sheet, c, totalIdx) {
      const header = String(sheet.cells[`0,${c}`]?.raw || '').trim() || `${colToLetter(c)}열`;
      const dataEnd = totalIdx !== null ? totalIdx - 1 : getMaxPopulatedRow(sheet);
      let numCount = 0;
      let valCount = 0;
      let lastFormula = '';
      let lastFormulaRow = -1;
      const freq = new Map();

      for (let r = 1; r <= dataEnd; r++) {
        const raw = String(sheet.cells[`${r},${c}`]?.raw ?? '').trim();
        if (!raw) continue;
        valCount++;
        if (raw.startsWith('=')) {
          lastFormula = raw;
          lastFormulaRow = r;
          continue;
        }
        const cleaned = raw.replace(/[,₩%\s]/g, '');
        if (/^-?\d+(\.\d+)?$/.test(cleaned)) numCount++;
        else freq.set(raw, (freq.get(raw) || 0) + 1);
      }

      const isDate = /날짜|일자|일시|date/i.test(header);
      const isFormula = Boolean(lastFormula);
      const isTextHint = /내역|설명|비고|내용|메모|구분|이름|명|분류|결제수단|note|memo|desc|name/i.test(header);
      const isNumeric = !isDate && !isFormula && !isTextHint && (
        valCount > 0
          ? (numCount / valCount >= 0.6)
          : /금액|예산|단가|수량|가격|\(원\)|합계|매출|비용|원가|수익|%|비율|price|qty|amount|total|cost/i.test(header)
      );
      const chips = (!isNumeric && !isDate && !isFormula && freq.size > 0 && freq.size <= 12)
        ? Array.from(freq.entries()).sort((a, b) => b[1] - a[1]).slice(0, 6).map(([v]) => v)
        : [];
      return { col: c, header, isDate, isNumeric, isFormula, lastFormula, lastFormulaRow, chips };
    },
    getTargetRowIndex(sheet, totalIdx) {
      if (this.mode === 'edit') return Math.max(1, selectedRow);
      if (totalIdx !== null) return totalIdx;
      return Math.max(1, getNextEmptyRow(sheet));
    },
    render() {
      const sheet = getActiveSheet();
      const body = document.getElementById('officeRowFormBody');
      if (!sheet || !body) return;
      body.textContent = '';

      const totalIdx = detectTotalRowIndex(sheet);
      const targetRow = this.getTargetRowIndex(sheet, totalIdx);

      const tabs = document.createElement('div');
      tabs.className = 'form-mode-tabs';
      const addTab = document.createElement('button');
      addTab.type = 'button';
      addTab.className = `form-mode-tab ${this.mode === 'add' ? 'active' : ''}`;
      addTab.appendChild(svgIcon('plus', 14, 2.2));
      addTab.appendChild(document.createTextNode('새 행 추가'));
      addTab.addEventListener('click', () => { this.mode = 'add'; this.render(); });

      const editTab = document.createElement('button');
      editTab.type = 'button';
      editTab.className = `form-mode-tab ${this.mode === 'edit' ? 'active' : ''}`;
      editTab.appendChild(svgIcon('edit', 13, 2));
      editTab.appendChild(document.createTextNode(`${Math.max(1, selectedRow) + 1}행 편집`));
      editTab.addEventListener('click', () => { this.mode = 'edit'; this.render(); });

      tabs.appendChild(addTab);
      tabs.appendChild(editTab);
      body.appendChild(tabs);

      let maxHeaderCol = -1;
      for (let c = 0; c < sheet.cols; c++) {
        if (String(sheet.cells[`0,${c}`]?.raw || '').trim() !== '') maxHeaderCol = c;
      }
      if (maxHeaderCol < 0) maxHeaderCol = Math.min(4, sheet.cols - 1);

      if (this.mode === 'add' && totalIdx !== null) {
        const toggleRow = document.createElement('label');
        toggleRow.className = 'form-toggle-row';
        const cb = document.createElement('input');
        cb.type = 'checkbox';
        cb.id = 'rowFormInsertBeforeTotal';
        cb.checked = true;
        const txt = document.createElement('span');
        txt.textContent = `합계 행(${totalIdx + 1}행) 위에 삽입 및 SUM 범위 자동 갱신`;
        toggleRow.appendChild(cb);
        toggleRow.appendChild(txt);
        body.appendChild(toggleRow);
      }

      this.fieldsMeta = [];
      for (let c = 0; c <= maxHeaderCol; c++) {
        const meta = this.inferColumnMeta(sheet, c, totalIdx);
        this.fieldsMeta.push(meta);

        const card = document.createElement('div');
        card.className = 'form-field-card';
        const top = document.createElement('div');
        top.className = 'form-field-top';
        const lbl = document.createElement('label');
        lbl.className = 'form-field-label';
        lbl.textContent = `${colToLetter(c)} · ${meta.header}`;
        top.appendChild(lbl);
        if (meta.isFormula) {
          const tag = document.createElement('span');
          tag.className = 'form-field-tag';
          tag.textContent = '수식 자동';
          top.appendChild(tag);
        } else if (meta.isNumeric) {
          const tag = document.createElement('span');
          tag.className = 'form-field-tag';
          tag.textContent = '숫자';
          top.appendChild(tag);
        }
        card.appendChild(top);

        const inputRow = document.createElement('div');
        inputRow.className = 'form-input-row';
        const input = document.createElement('input');
        input.className = 'form-field-input';
        input.id = `rowFormInput_${c}`;
        input.dataset.col = String(c);

        if (this.mode === 'edit') {
          input.value = String(sheet.cells[`${targetRow},${c}`]?.raw ?? '');
        } else if (meta.isFormula && meta.lastFormula) {
          input.value = translateFormulaRow(meta.lastFormula, meta.lastFormulaRow, targetRow);
        } else if (meta.isDate) {
          input.type = 'date';
          input.value = new Date().toISOString().slice(0, 10);
        }

        if (meta.isNumeric) {
          input.setAttribute('inputmode', 'decimal');
          input.placeholder = '숫자 입력';
        } else if (!meta.isDate) {
          input.placeholder = `${meta.header} 입력`;
        }
        inputRow.appendChild(input);

        if (meta.isNumeric) {
          const b000 = document.createElement('button');
          b000.type = 'button';
          b000.className = 'form-inline-chip';
          b000.textContent = '000';
          b000.addEventListener('click', () => { input.value = (input.value || '') + '000'; input.focus(); });
          const b10k = document.createElement('button');
          b10k.type = 'button';
          b10k.className = 'form-inline-chip';
          b10k.textContent = '+1만';
          b10k.addEventListener('click', () => {
            const cur = parseFloat(String(input.value).replace(/,/g, '')) || 0;
            input.value = String(cur + 10000);
            input.focus();
          });
          inputRow.appendChild(b000);
          inputRow.appendChild(b10k);
        } else if (meta.isDate) {
          const todayBtn = document.createElement('button');
          todayBtn.type = 'button';
          todayBtn.className = 'form-inline-chip';
          todayBtn.textContent = '오늘';
          todayBtn.addEventListener('click', () => {
            input.value = new Date().toISOString().slice(0, 10);
          });
          inputRow.appendChild(todayBtn);
        }
        card.appendChild(inputRow);

        if (meta.chips.length) {
          const chipWrap = document.createElement('div');
          chipWrap.className = 'form-value-chips';
          meta.chips.forEach((val) => {
            const chip = document.createElement('button');
            chip.type = 'button';
            chip.className = 'form-val-chip';
            chip.textContent = val;
            chip.addEventListener('click', () => { input.value = val; });
            chipWrap.appendChild(chip);
          });
          card.appendChild(chipWrap);
        }

        body.appendChild(card);
      }

      setTimeout(() => document.getElementById('rowFormInput_0')?.focus(), 80);
    },
    save(keepOpen = false) {
      const sheet = getActiveSheet();
      if (!sheet) return;
      const totalIdx = detectTotalRowIndex(sheet);
      const insertBeforeTotal = this.mode === 'add' && totalIdx !== null &&
        (document.getElementById('rowFormInsertBeforeTotal')?.checked ?? true);

      const rowValues = this.fieldsMeta.map((m) => {
        const elInput = document.getElementById(`rowFormInput_${m.col}`);
        return elInput ? elInput.value.trim() : '';
      });

      if (rowValues.every((v) => v === '')) {
        if (typeof showToast === 'function') showToast('입력된 값이 없습니다.');
        return;
      }

      ExcelUndoManager.beginBatch();
      try {
        if (this.mode === 'edit') {
          const targetR = Math.max(1, selectedRow);
          rowValues.forEach((val, idx) => {
            const c = this.fieldsMeta[idx].col;
            setCellRawValue(targetR, c, val, false, true);
          });
          selectedRow = targetR;
        } else {
          const action = insertBeforeTotal
            ? { op: 'insert_rows', at_row: totalIdx, rows: [rowValues] }
            : { op: 'append_rows', before_total: false, rows: [rowValues] };
          const result = applyActionsToSheets(excelSheets, activeSheetIdx, [action]);
          excelSheets = result.sheets;
          activeSheetIdx = result.activeSheetIdx;
          selectedRow = insertBeforeTotal ? totalIdx : getMaxPopulatedRow(excelSheets[activeSheetIdx]);
        }
        if (typeof invalidateHyperFormulaCache === 'function') invalidateHyperFormulaCache();
        if (typeof saveExcelState === 'function') saveExcelState();
        if (typeof renderExcelWorkspace === 'function') renderExcelWorkspace();
      } finally {
        ExcelUndoManager.endBatch();
      }

      const td = document.querySelector(`td.excel-cell[data-r="${selectedRow}"][data-c="0"]`);
      if (td) td.scrollIntoView({ block: 'center', inline: 'nearest' });

      if (keepOpen) {
        this.mode = 'add';
        this.render();
        showToastWithUndo(`${selectedRow + 1}행 저장 완료 · 다음 행 입력`);
      } else {
        closeOverlay('officeRowFormModal');
        showToastWithUndo(`${selectedRow + 1}행 저장 완료`);
      }
    },
  };
  window.OfficeRowForm = OfficeRowForm;

  /* ==================== 8. SMART MOBILE QUICK INPUT BAR ==================== */
  const OfficeQuickInput = {
    tapRefActive: false,
    _hideTimer: null,
    isTapRefActive() {
      return this.tapRefActive;
    },
    show() {
      clearTimeout(this._hideTimer);
      if (currentMode !== 'excel') return;
      document.getElementById('officeQuickBar')?.classList.add('open');
      syncViewportMetrics();
    },
    scheduleHide() {
      clearTimeout(this._hideTimer);
      this._hideTimer = setTimeout(() => {
        if (this.tapRefActive) return;
        const active = document.activeElement;
        if (active && (active.id === 'excelFormulaInput' || active.classList?.contains('excel-cell-editor'))) {
          return;
        }
        document.getElementById('officeQuickBar')?.classList.remove('open');
        syncViewportMetrics();
      }, 220);
    },
    getActiveTargetInput() {
      const active = document.activeElement;
      if (active && (active.id === 'excelFormulaInput' || active.classList?.contains('excel-cell-editor'))) {
        return active;
      }
      return document.getElementById('excelFormulaInput');
    },
    insertText(token) {
      const input = this.getActiveTargetInput();
      if (!input) return;
      input.focus();
      const start = input.selectionStart ?? input.value.length;
      const end = input.selectionEnd ?? input.value.length;
      input.value = input.value.slice(0, start) + token + input.value.slice(end);
      const pos = start + token.length;
      try { input.setSelectionRange(pos, pos); } catch (_) {}
      input.dispatchEvent(new Event('input', { bubbles: true }));
    },
    addAmount(delta) {
      const input = this.getActiveTargetInput();
      if (!input) return;
      const cur = parseFloat(String(input.value).replace(/,/g, '')) || 0;
      input.value = String(cur + delta);
      input.focus();
      input.dispatchEvent(new Event('input', { bubbles: true }));
    },
    toggleTapRef() {
      this.tapRefActive = !this.tapRefActive;
      const btn = document.getElementById('quickTapRefBtn');
      if (btn) btn.classList.toggle('active', this.tapRefActive);
      const formulaInput = document.getElementById('excelFormulaInput');
      if (this.tapRefActive) {
        if (typeof editingCellInput !== 'undefined' && editingCellInput?.input && formulaInput) {
          formulaInput.value = editingCellInput.input.value;
          if (typeof commitInlineCellEdit === 'function') commitInlineCellEdit();
        }
        if (formulaInput && !formulaInput.value.startsWith('=')) {
          formulaInput.value = '=' + formulaInput.value;
        }
        formulaInput?.focus();
        this.show();
        if (typeof showToast === 'function') showToast('셀 선택 ON · 시트 셀을 탭하면 주소가 입력됩니다.');
      } else {
        if (typeof showToast === 'function') showToast('셀 선택 OFF');
      }
    },
    handleGridCellTap(r, c) {
      if (!this.tapRefActive) return false;
      const addr = `${colToLetter(c)}${r + 1}`;
      const input = document.getElementById('excelFormulaInput');
      if (!input) return false;
      this.insertText(addr);
      return true;
    },
    commitAndMove(dr, dc) {
      this.tapRefActive = false;
      document.getElementById('quickTapRefBtn')?.classList.remove('active');
      if (typeof editingCellInput !== 'undefined' && editingCellInput) {
        if (typeof commitInlineCellEdit === 'function') commitInlineCellEdit();
      } else if (typeof confirmFormulaBarEdit === 'function') {
        confirmFormulaBarEdit();
      }
      if (typeof selectExcelCell === 'function') {
        selectExcelCell(selectedRow + dr, selectedCol + dc);
      }
    },
  };
  window.OfficeQuickInput = OfficeQuickInput;

  /* ==================== 9. DOM BUILDER & INITIALIZATION ==================== */
  function openOverlay(id) {
    document.getElementById(id)?.classList.add('open');
  }
  function closeOverlay(id) {
    document.getElementById(id)?.classList.remove('open');
  }
  function el(tag, attrs = {}, children = []) {
    const node = document.createElement(tag);
    Object.keys(attrs).forEach((k) => {
      if (k === 'className') node.className = attrs[k];
      else if (k === 'textContent') node.textContent = attrs[k];
      else if (k.startsWith('on') && typeof attrs[k] === 'function') {
        node.addEventListener(k.slice(2).toLowerCase(), attrs[k]);
      } else node.setAttribute(k, attrs[k]);
    });
    children.forEach((ch) => {
      if (typeof ch === 'string') node.appendChild(document.createTextNode(ch));
      else if (ch) node.appendChild(ch);
    });
    return node;
  }

  function makeSheetHeader(iconName, titleText, onClose) {
    return el('div', { className: 'office-sheet-header' }, [
      el('div', { className: 'office-sheet-title' }, [
        svgIcon(iconName, 17, 1.9),
        el('h3', { textContent: titleText }),
      ]),
      el('button', {
        type: 'button',
        className: 'office-sheet-close',
        'aria-label': '닫기',
        onClick: onClose,
      }, [svgIcon('x', 18)]),
    ]);
  }

  function makeFmtBtn(iconName, label, onClick) {
    return el('button', { type: 'button', className: 'fmt-btn', onClick }, [
      iconName ? svgIcon(iconName, 14, 2) : null,
      el('span', { textContent: label }),
    ]);
  }

  function buildSuiteDOM() {
    const mount = document.getElementById('officeMobileSuiteRoot');
    if (!mount) return;

    // 1. Expandable Zero-Wrap AI Chat Drawer
    const drawer = el('div', { id: 'officeAiDrawer', className: 'office-ai-drawer' }, [
      el('div', { className: 'sheet-grabber', 'aria-hidden': 'true' }),
      el('div', { className: 'drawer-header' }, [
        el('div', { className: 'drawer-title' }, [
          el('span', { className: 'drawer-title-icon' }, [svgIcon('sparkles', 16, 2)]),
          el('span', { className: 'drawer-title-text', textContent: 'AI 어시스턴트' }),
          el('span', { id: 'aiDrawerEngineBadge', className: 'drawer-badge', textContent: 'Flash' }),
        ]),
        el('div', { className: 'drawer-header-actions' }, [
          el('button', {
            type: 'button',
            className: 'drawer-icon-btn',
            title: '새 대화',
            'aria-label': '새 대화',
            onClick: () => OfficeAIChat.resetConversation(),
          }, [svgIcon('rotateCcw', 16)]),
          el('button', {
            type: 'button',
            className: 'drawer-icon-btn',
            title: '닫기',
            'aria-label': '닫기',
            onClick: () => OfficeAIChat.toggleDrawer(false),
          }, [svgIcon('x', 18)]),
        ]),
      ]),
      el('div', { className: 'drawer-suggestions' }, [
        el('button', {
          type: 'button',
          className: 'ai-suggest-chip',
          onClick: () => OfficeAIChat.send('오늘 점심 식비 12000원을 합계 행 위에 추가하고 SUM 수식도 맞춰줘'),
        }, [svgIcon('plus', 13, 2.2), el('span', { textContent: '식비 행 추가' })]),
        el('button', {
          type: 'button',
          className: 'ai-suggest-chip',
          onClick: () => OfficeAIChat.send('금액이 들어있는 숫자 열에 천단위 콤마와 통화(₩) 서식을 적용해줘'),
        }, [svgIcon('sliders', 13), el('span', { textContent: '통화(₩) 서식' })]),
        el('button', {
          type: 'button',
          className: 'ai-suggest-chip',
          onClick: () => OfficeAIChat.send('현재 시트 데이터를 요약 분석해서 핵심 합계·평균·주의할 항목을 알려줘'),
        }, [svgIcon('sparkles', 13), el('span', { textContent: '시트 요약 분석' })]),
        el('button', {
          type: 'button',
          className: 'ai-suggest-chip',
          onClick: () => OfficeAIChat.send('현재 시트 핵심 지표로 새 요약 시트를 만들어줘'),
        }, [svgIcon('table', 13), el('span', { textContent: '요약 시트 생성' })]),
        el('button', {
          type: 'button',
          className: 'ai-suggest-chip agy',
          onClick: () => OfficeAIChat.send('이 시트 구조를 분석하고 실무에 바로 쓸 개선 수식과 새 요약 시트를 제안·생성해줘', 'agy'),
        }, [svgIcon('layers', 13), el('span', { textContent: 'AGY 심화 분석' })]),
      ]),
      el('div', { id: 'aiDrawerMessages', className: 'drawer-messages' }),
    ]);
    document.body.appendChild(drawer);

    // 2. Contextual Quick Input Bar
    const quickBar = el('div', { id: 'officeQuickBar', className: 'office-quick-bar' });
    const quickItems = [
      { label: '=', cls: 'formula', fn: () => OfficeQuickInput.insertText('=') },
      { label: 'SUM(', cls: 'formula', fn: () => OfficeQuickInput.insertText('SUM(') },
      { label: 'AVERAGE(', cls: 'formula', fn: () => OfficeQuickInput.insertText('AVERAGE(') },
      { label: 'IF(', cls: 'formula', fn: () => OfficeQuickInput.insertText('IF(') },
      { label: '셀 선택', icon: 'crosshair', id: 'quickTapRefBtn', cls: 'tap-ref', fn: () => OfficeQuickInput.toggleTapRef() },
      { label: ':', cls: 'formula', fn: () => OfficeQuickInput.insertText(':') },
      { label: '(', cls: 'formula', fn: () => OfficeQuickInput.insertText('(') },
      { label: ')', cls: 'formula', fn: () => OfficeQuickInput.insertText(')') },
      { label: ',', cls: 'formula', fn: () => OfficeQuickInput.insertText(',') },
      { sep: true },
      { label: '000', fn: () => OfficeQuickInput.insertText('000') },
      { label: '+1만', fn: () => OfficeQuickInput.addAmount(10000) },
      { label: '오늘', fn: () => OfficeQuickInput.insertText(new Date().toISOString().slice(0, 10)) },
      { sep: true },
      { label: '다음 열', fn: () => OfficeQuickInput.commitAndMove(0, 1) },
      { label: '아래 행', fn: () => OfficeQuickInput.commitAndMove(1, 0) },
      { label: '확인', icon: 'check', cls: 'confirm', fn: () => OfficeQuickInput.commitAndMove(0, 0) },
    ];
    quickItems.forEach((it) => {
      if (it.sep) {
        quickBar.appendChild(el('div', { className: 'quick-sep' }));
        return;
      }
      const b = el('button', { type: 'button', className: `quick-chip ${it.cls || ''}` }, [
        it.icon ? svgIcon(it.icon, 13, 2.2) : null,
        el('span', { textContent: it.label }),
      ]);
      if (it.id) b.id = it.id;
      b.addEventListener('mousedown', (e) => { e.preventDefault(); it.fn(); });
      b.addEventListener('touchstart', (e) => { e.preventDefault(); it.fn(); }, { passive: false });
      quickBar.appendChild(b);
    });

    // 3. Preview Diff Card
    const previewCard = el('div', { id: 'aiPreviewCard', className: 'ai-preview-card' }, [
      el('div', { className: 'ai-preview-header' }, [
        el('div', { id: 'aiPreviewTitle', className: 'ai-preview-title' }),
      ]),
      el('div', { id: 'aiPreviewDiffs', className: 'ai-preview-diffs' }),
      el('div', { className: 'ai-preview-actions' }, [
        el('button', { type: 'button', className: 'ai-btn-apply', onClick: () => OfficeAIChat.applyPendingPreview() }, [
          svgIcon('check', 15, 2.4),
          el('span', { textContent: '시트에 적용' }),
        ]),
        el('button', { type: 'button', className: 'ai-btn-cancel', onClick: () => OfficeAIChat.clearPreview() }, [
          svgIcon('x', 15, 2.2),
          el('span', { textContent: '취소' }),
        ]),
      ]),
    ]);

    // 4. Image Attachment Strip
    const attachStrip = el('div', { id: 'aiAttachmentStrip', className: 'ai-attachment-strip' }, [
      el('img', { id: 'aiAttachThumb', className: 'ai-attach-thumb', alt: '첨부 이미지' }),
      el('span', { id: 'aiAttachLabel', className: 'ai-attach-label' }),
      el('button', {
        type: 'button',
        className: 'ai-attach-remove',
        'aria-label': '첨부 삭제',
        onClick: () => OfficeAIChat.clearImage(),
      }, [svgIcon('x', 14, 2.2)]),
    ]);

    // 5. Full-Width 2-Row AI Composer
    const camInput = el('input', {
      id: 'aiCameraInput',
      type: 'file',
      accept: 'image/*',
      capture: 'environment',
      hidden: 'hidden',
      onChange: (e) => OfficeAIChat.handleImageFile(e.target.files?.[0]),
    });

    const cmdInput = el('textarea', {
      id: 'aiCmdInput',
      className: 'ai-cmd-textarea',
      rows: '1',
      placeholder: '시트에 입력하거나 수정할 내용을 말해 주세요...',
      autocomplete: 'off',
      onInput: () => resizeComposerTextarea(),
      onFocus: () => {
        syncViewportMetrics();
        const box = document.getElementById('aiDrawerMessages');
        if (box) setTimeout(() => { box.scrollTop = box.scrollHeight; }, 120);
      },
      onKeydown: (e) => {
        if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) {
          e.preventDefault();
          OfficeAIChat.send();
        }
      },
    });

    const aiBar = el('div', { id: 'officeAiBar', className: 'office-ai-bar' }, [
      el('div', { className: 'ai-composer-card' }, [
        cmdInput,
        el('div', { className: 'ai-composer-toolbar' }, [
          el('div', { className: 'ai-tools-left' }, [
            el('button', {
              type: 'button',
              className: 'ai-ghost-btn',
              title: '사진·영수증 스캔',
              'aria-label': '사진·영수증 스캔',
              onClick: () => camInput.click(),
            }, [svgIcon('camera', 18)]),
            el('button', {
              id: 'aiVoiceBtn',
              type: 'button',
              className: 'ai-ghost-btn',
              title: '한국어 음성 입력',
              'aria-label': '음성 입력',
              onClick: () => OfficeAIChat.toggleVoice(),
            }, [svgIcon('mic', 18)]),
            el('button', {
              type: 'button',
              className: 'ai-ghost-btn',
              title: '텍스트 스마트 붙여넣기',
              'aria-label': '텍스트 붙여넣기',
              onClick: () => {
                openOverlay('smartPasteModal');
                setTimeout(() => document.getElementById('smartPasteTextarea')?.focus(), 80);
              },
            }, [svgIcon('clipboard', 17)]),
            el('div', { id: 'aiEngineSegment', className: 'ai-engine-segment', role: 'group', 'aria-label': 'AI 엔진 선택' }, [
              el('button', {
                id: 'aiSegFlashBtn',
                type: 'button',
                className: 'ai-seg-btn active',
                textContent: 'Flash',
                onClick: () => OfficeAIChat.setEngine('fast'),
              }),
              el('button', {
                id: 'aiSegAgyBtn',
                type: 'button',
                className: 'ai-seg-btn',
                textContent: 'AGY',
                onClick: () => OfficeAIChat.setEngine('agy'),
              }),
            ]),
          ]),
          el('div', { className: 'ai-tools-right' }, [
            el('button', {
              id: 'aiDrawerToggleBtn',
              type: 'button',
              className: 'ai-ghost-btn',
              title: '대화창 열기',
              'aria-label': '대화창 열기',
              onClick: () => OfficeAIChat.toggleDrawer(),
            }, [svgIcon('chevronUp', 18)]),
            el('button', {
              id: 'aiSendBtn',
              type: 'button',
              className: 'ai-send-btn',
              title: '전송',
              'aria-label': '전송',
              onClick: () => OfficeAIChat.send(),
            }, [svgIcon('arrowUp', 18, 2.3)]),
          ]),
        ]),
      ]),
      camInput,
    ]);

    const dock = el('div', { id: 'officeAiDock', className: 'office-ai-dock' }, [
      quickBar,
      previewCard,
      attachStrip,
      aiBar,
    ]);
    const statusbar = document.querySelector('.ms-statusbar');
    if (statusbar && statusbar.parentNode) {
      statusbar.parentNode.insertBefore(dock, statusbar);
    } else {
      mount.appendChild(dock);
    }

    // 6. Card Row Input Form Sheet
    mount.appendChild(el('div', {
      id: 'officeRowFormModal',
      className: 'office-overlay',
      onClick: (e) => { if (e.target.id === 'officeRowFormModal') closeOverlay('officeRowFormModal'); },
    }, [
      el('div', { className: 'office-sheet' }, [
        el('div', { className: 'sheet-grabber', 'aria-hidden': 'true' }),
        makeSheetHeader('rowPlus', '카드형 행 입력', () => closeOverlay('officeRowFormModal')),
        el('div', { id: 'officeRowFormBody', className: 'office-sheet-body' }),
        el('div', { className: 'office-sheet-footer' }, [
          el('button', { type: 'button', className: 'office-btn-secondary', textContent: '저장 후 닫기', onClick: () => OfficeRowForm.save(false) }),
          el('button', { type: 'button', className: 'office-btn-primary', textContent: '저장 + 다음 행', onClick: () => OfficeRowForm.save(true) }),
        ]),
      ]),
    ]));

    // 7. Mode-Aware Mobile Tools & Ribbon Bottom Sheet
    mount.appendChild(el('div', {
      id: 'officeFormatModal',
      className: 'office-overlay',
      onClick: (e) => { if (e.target.id === 'officeFormatModal') closeOverlay('officeFormatModal'); },
    }, [
      el('div', { className: 'office-sheet' }, [
        el('div', { className: 'sheet-grabber', 'aria-hidden': 'true' }),
        makeSheetHeader('sliders', 'Excel 서식 및 도구', () => closeOverlay('officeFormatModal')),
        el('div', { id: 'officeFormatBody', className: 'office-sheet-body fmt-sheet-body' }),
      ]),
    ]));
    renderFormatSheetForMode(typeof currentMode !== 'undefined' ? currentMode : 'excel');

    // 8. Smart Paste Modal
    mount.appendChild(el('div', {
      id: 'smartPasteModal',
      className: 'office-overlay',
      onClick: (e) => { if (e.target.id === 'smartPasteModal') closeOverlay('smartPasteModal'); },
    }, [
      el('div', { className: 'office-sheet' }, [
        el('div', { className: 'sheet-grabber', 'aria-hidden': 'true' }),
        makeSheetHeader('clipboard', '텍스트 스마트 붙여넣기', () => closeOverlay('smartPasteModal')),
        el('div', { className: 'office-sheet-body' }, [
          el('div', {
            style: 'font-size:13px;color:#526058;line-height:1.5;',
            textContent: '카톡 메시지, 결제 문자, 메모를 붙여넣으면 현재 시트 1행 헤더 열에 맞춰 자동으로 행을 정리합니다.',
          }),
          el('textarea', {
            id: 'smartPasteTextarea',
            className: 'smart-paste-textarea',
            placeholder: '예: 12/23 출장 택시비 24,000원, 점심 식대 15,000원',
          }),
        ]),
        el('div', { className: 'office-sheet-footer' }, [
          el('button', { type: 'button', className: 'office-btn-secondary', textContent: '취소', onClick: () => closeOverlay('smartPasteModal') }),
          el('button', {
            type: 'button',
            className: 'office-btn-primary',
            onClick: () => {
              const txt = (document.getElementById('smartPasteTextarea')?.value || '').trim();
              if (!txt) {
                if (typeof showToast === 'function') showToast('붙여넣을 내용을 입력해 주세요.');
                return;
              }
              closeOverlay('smartPasteModal');
              document.getElementById('smartPasteTextarea').value = '';
              OfficeAIChat.send(`아래 비정형 텍스트에서 항목·금액·날짜 등을 추출해 현재 시트의 1행 헤더 열 구조에 맞춰 행으로 추가해 주세요:\n\n${txt}`);
            },
          }, [svgIcon('sparkles', 15, 2), el('span', { textContent: '표에 채우기' })]),
        ]),
      ]),
    ]));

    // 9. Cloud Sync & File Open Modal
    mount.appendChild(el('div', {
      id: 'cloudDocsModal',
      className: 'office-overlay',
      onClick: (e) => { if (e.target.id === 'cloudDocsModal') closeOverlay('cloudDocsModal'); },
    }, [
      el('div', { className: 'office-sheet' }, [
        el('div', { className: 'sheet-grabber', 'aria-hidden': 'true' }),
        makeSheetHeader('cloud', '개인 클라우드 & 파일', () => closeOverlay('cloudDocsModal')),
        el('div', { className: 'office-sheet-body' }, [
          el('div', { style: 'display:grid;grid-template-columns:1fr 1fr;gap:8px;' }, [
            el('button', {
              type: 'button',
              className: 'office-btn-secondary',
              onClick: () => { closeOverlay('cloudDocsModal'); createNewDocument(); },
            }, [svgIcon('filePlus', 16), el('span', { textContent: '새 파일 만들기' })]),
            el('button', {
              type: 'button',
              className: 'office-btn-secondary',
              onClick: () => { closeOverlay('cloudDocsModal'); triggerGlobalFileOpen(); },
            }, [svgIcon('folderOpen', 16), el('span', { textContent: '기기에서 열기' })]),
          ]),
          el('div', { className: 'cloud-status-box' }, [
            el('span', { id: 'cloudHealthText', textContent: '연결 대기 중' }),
            el('button', {
              id: 'pwaInstallBtn',
              type: 'button',
              className: 'cloud-mini-btn load',
              style: 'display:none;',
              onClick: async () => {
                if (!deferredInstallPrompt) return;
                deferredInstallPrompt.prompt();
                await deferredInstallPrompt.userChoice;
                deferredInstallPrompt = null;
              },
            }, [svgIcon('download', 13, 2.1), el('span', { textContent: '앱 설치' })]),
          ]),
          el('label', { className: 'form-toggle-row' }, [
            el('input', {
              id: 'cloudAutoSyncToggle',
              type: 'checkbox',
              onChange: (e) => {
                OfficeHubAPI.setAutoSync(e.target.checked);
                if (typeof showToast === 'function') showToast(e.target.checked ? '자동 저장 ON (3초 디바운스)' : '자동 저장 OFF');
              },
            }),
            el('span', { textContent: '수정 시 3초 후 개인 클라우드 자동 저장' }),
          ]),
          el('div', { style: 'display:flex;gap:8px;' }, [
            el('button', {
              type: 'button',
              className: 'office-btn-primary',
              onClick: async () => { await OfficeHubAPI.saveCurrentDoc(false); await OfficeHubAPI.renderDocsModal(); },
            }, [svgIcon('cloud', 15), el('span', { id: 'cloudSaveModeLabel', textContent: '현재 문서 저장' })]),
            el('button', {
              type: 'button',
              className: 'office-btn-secondary',
              textContent: '새 이름으로 저장',
              onClick: () => OfficeHubAPI.saveAsNewDoc(),
            }),
          ]),
          el('div', { className: 'fmt-section-title', textContent: '개인 클라우드 문서 목록' }),
          el('div', { id: 'cloudVaultToolbar', className: 'cloud-vault-toolbar' }, [
            el('span', { id: 'cloudVaultFolderText', textContent: 'Documents 폴더 전용 (저장: Documents/NewtOffice)' }),
            el('a', {
              id: 'cloudVaultOpenLink',
              className: 'cloud-vault-link',
              href: 'https://files.chemplantstudio.com',
              target: '_blank',
              rel: 'noopener noreferrer',
              textContent: '파일 브라우저 ↗',
            }),
          ]),
          el('div', { id: 'cloudDocFilterBar', className: 'cloud-filter-bar', role: 'tablist', 'aria-label': '문서 종류 필터' }),
          el('div', { id: 'cloudDocsList', className: 'cloud-doc-list' }),
        ]),
      ]),
    ]));

    // 10. PIN Login Modal
    mount.appendChild(el('div', {
      id: 'officePinModal',
      className: 'office-overlay',
      onClick: (e) => { if (e.target.id === 'officePinModal') OfficeHubAPI.cancelPin(); },
    }, [
      el('div', { className: 'office-sheet', style: 'max-width:360px;' }, [
        el('div', { className: 'sheet-grabber', 'aria-hidden': 'true' }),
        makeSheetHeader('lock', '홈서버 인증', () => OfficeHubAPI.cancelPin()),
        el('div', { className: 'office-sheet-body' }, [
          el('div', { style: 'font-size:13px;color:#526058;line-height:1.5;', textContent: 'AI 기능과 클라우드 동기화를 사용하려면 스마트 비서 PIN을 입력해 주세요.' }),
          el('input', {
            id: 'officePinInput',
            type: 'password',
            className: 'form-field-input',
            placeholder: 'PIN 또는 비밀번호 입력',
            onKeydown: (e) => {
              if (e.key === 'Enter') OfficeHubAPI.submitPin(e.target.value);
            },
          }),
          el('div', { id: 'officePinError', style: 'font-size:12px;color:#c53030;min-height:16px;' }),
        ]),
        el('div', { className: 'office-sheet-footer' }, [
          el('button', { type: 'button', className: 'office-btn-secondary', textContent: '취소', onClick: () => OfficeHubAPI.cancelPin() }),
          el('button', {
            type: 'button',
            className: 'office-btn-primary',
            textContent: '확인',
            onClick: () => OfficeHubAPI.submitPin(document.getElementById('officePinInput')?.value || ''),
          }),
        ]),
      ]),
    ]));

    // Calm, concise welcome message
    OfficeAIChat.appendMessage(
      'assistant',
      '행 추가, 수식 작성, 영수증 사진 스캔, 카톡 텍스트 정리를 말로 지시해 보세요. 모든 수정은 미리보기 확인 후 적용됩니다.'
    );
  }

  function makeSwatchRow(labelText, colors, onPick, ariaPrefix) {
    return el('div', { className: 'fmt-color-row' }, [
      el('span', { className: 'fmt-color-label', textContent: labelText }),
      el('div', { className: 'fmt-swatches' }, colors.map((col) => el('button', {
        type: 'button',
        className: 'fmt-swatch',
        style: `background:${col};`,
        'aria-label': `${ariaPrefix} ${col}`,
        onClick: () => onPick(col),
      }))),
    ]);
  }

  function renderFormatSheetForMode(mode) {
    const activeMode = mode || (typeof currentMode !== 'undefined' ? currentMode : 'excel');
    const body = document.getElementById('officeFormatBody');
    const titleEl = document.querySelector('#officeFormatModal .office-sheet-title h3');
    if (!body) return;
    body.textContent = '';

    const closeModal = () => closeOverlay('officeFormatModal');

    if (activeMode === 'slides') {
      if (titleEl) titleEl.textContent = 'HTML 슬라이드 도구';
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '자유 개체 추가 · 서식' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn('type', '텍스트 상자', () => { closeModal(); window.NewtHtmlSlides?.addFreeItem('text'); }),
          makeFmtBtn('box', '도형 (36종)', () => { closeModal(); window.NewtHtmlSlides?.openShapeGallery('add'); }),
          makeFmtBtn('arrowRight', '자유 다각형', () => { closeModal(); window.NewtHtmlSlides?.startDrawShapeMode('polygon'); }),
          makeFmtBtn('sliders', '점 편집', () => { closeModal(); window.NewtHtmlSlides?.togglePointEditMode(); }),
          makeFmtBtn('barChart', '그래프', () => { closeModal(); window.NewtHtmlSlides?.addFreeItem('chart', { chartType: 'bar' }); }),
          makeFmtBtn(null, '팔레트', () => { closeModal(); window.NewtHtmlSlides?.openPaletteStudio(); }),
          makeFmtBtn(null, '표 삽입', () => { closeModal(); window.NewtHtmlSlides?.addFreeItem('table'); }),
          makeFmtBtn(null, '아이콘(48)', () => { closeModal(); window.NewtHtmlSlides?.openIconGallery(); }),
          makeFmtBtn('sparkles', '자동 다듬기', () => { closeModal(); window.NewtHtmlSlides?.autoPolishSlide(); }),
          makeFmtBtn(null, '주석 핀(ⓘ)', () => { closeModal(); window.NewtHtmlSlides?.addFreeItem('pin'); }),
          makeFmtBtn('sparkles', '주석 편집', () => { closeModal(); window.NewtHtmlSlides?.openTooltipEditor(); }),
          makeFmtBtn('sliders', '툴팁 설정', () => { closeModal(); window.NewtHtmlSlides?.openTooltipSettings(); }),
        ]),
        el('div', { className: 'fmt-section-title', style: 'margin-top:8px;', textContent: '슬라이드 · AI' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn('plus', '새 슬라이드', () => { closeModal(); window.NewtHtmlSlides?.openLayoutPicker('add'); }),
          makeFmtBtn('layers', '레이아웃', () => { closeModal(); window.NewtHtmlSlides?.openLayoutPicker('convert'); }),
          makeFmtBtn('sparkles', 'AI 생성', () => { closeModal(); window.NewtHtmlSlides?.openAiModal(); }),
          makeFmtBtn('play', '발표 시작', () => { closeModal(); window.NewtHtmlSlides?.startPresentation(false); }),
          makeFmtBtn('undo', '취소', () => window.NewtHtmlSlides?.undo()),
          makeFmtBtn('redo', '다시', () => window.NewtHtmlSlides?.redo()),
          makeFmtBtn('copyPlus', '복제', () => { window.NewtHtmlSlides?.duplicateSlide(); closeModal(); }),
          makeFmtBtn('trash', '삭제', () => { window.NewtHtmlSlides?.deleteSlide(); closeModal(); }),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '테마 · 템플릿 · 파일' }),
        el('div', { className: 'fmt-grid fmt-grid-3' }, [
          makeFmtBtn(null, '네이비', () => { window.NewtHtmlSlides?.setTheme('navy'); closeModal(); }),
          makeFmtBtn(null, '화이트', () => { window.NewtHtmlSlides?.setTheme('clean'); closeModal(); }),
          makeFmtBtn(null, '다크 테크', () => { window.NewtHtmlSlides?.setTheme('dark'); closeModal(); }),
          makeFmtBtn(null, '에메랄드', () => { window.NewtHtmlSlides?.setTheme('emerald'); closeModal(); }),
          makeFmtBtn(null, '코랄', () => { window.NewtHtmlSlides?.setTheme('coral'); closeModal(); }),
          makeFmtBtn(null, '웜 샌드', () => { window.NewtHtmlSlides?.setTheme('sand'); closeModal(); }),
        ]),
        el('div', { className: 'fmt-grid fmt-grid-2', style: 'margin-top:8px;' }, [
          makeFmtBtn('fileText', '템플릿 갤러리', () => { closeModal(); window.NewtHtmlSlides?.openTemplateModal(); }),
          makeFmtBtn('download', '.html 저장', () => { closeModal(); window.NewtHtmlSlides?.exportHtml(); }),
          makeFmtBtn('layers', '앱 전환', () => { closeModal(); toggleWaffleMenu(new Event('click')); }),
          makeFmtBtn('folderOpen', '파일 열기', () => { closeModal(); triggerGlobalFileOpen(); }),
        ]),
      ]));
      return;
    }

    if (activeMode === 'pdf') {
      if (titleEl) titleEl.textContent = 'PDF 편집 · 변환 · AI 도구';
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '주석 · 서명' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn('type', '텍스트', () => { window.NewtPdfStudio?.setTool('text'); closeModal(); }),
          makeFmtBtn('highlight', '형광펜', () => { window.NewtPdfStudio?.setTool('highlight'); closeModal(); }),
          makeFmtBtn('edit', '서명', () => { closeModal(); window.NewtPdfStudio?.openSignatureModal(); }),
          makeFmtBtn('undo', '주석 취소', () => { window.NewtPdfStudio?.undoAnnotation(); }),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '페이지 정리 (병합 · 분리 · 회전)' }),
        el('div', { className: 'fmt-grid fmt-grid-2' }, [
          makeFmtBtn('plus', 'PDF 병합', () => { closeModal(); window.NewtPdfStudio?.triggerMergePdf(); }),
          makeFmtBtn('scissors', '페이지 추출', () => { closeModal(); window.NewtPdfStudio?.extractPagesPrompt(); }),
          makeFmtBtn('redo', '90° 회전', () => { window.NewtPdfStudio?.rotateCurrentPage(); closeModal(); }),
          makeFmtBtn('trash', '페이지 삭제', () => { window.NewtPdfStudio?.deleteCurrentPage(); closeModal(); }),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: 'AI · 오피스 변환 · 파일' }),
        el('div', { className: 'fmt-grid fmt-grid-2' }, [
          makeFmtBtn('sparkles', 'AI 요약 · 질문', () => { closeModal(); window.NewtPdfStudio?.openAiModal(); }),
          makeFmtBtn('fileText', 'PDF → Word', () => { closeModal(); window.NewtPdfStudio?.sendPdfToWord(); }),
          makeFmtBtn('grid', 'PDF 표 → Excel', () => { closeModal(); window.NewtPdfStudio?.extractPdfTablesToExcel(); }),
          makeFmtBtn('download', '.pdf 저장', () => { closeModal(); window.NewtPdfStudio?.downloadPdf(); }),
          makeFmtBtn('filePlus', '빈 PDF 만들기', () => { closeModal(); window.NewtPdfStudio?.createBlankPdf(); }),
          makeFmtBtn('layers', '앱 전환', () => { closeModal(); toggleWaffleMenu(new Event('click')); }),
        ]),
      ]));
      return;
    }

    if (activeMode === 'word') {
      if (titleEl) titleEl.textContent = 'Word 문서 서식 및 도구';
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '실행 취소 · 클립보드' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn('undo', '취소', () => execWordCmd('undo')),
          makeFmtBtn('redo', '다시', () => execWordCmd('redo')),
          makeFmtBtn('copy', '복사', () => execWordCmd('copy')),
          makeFmtBtn('clipboard', '붙여넣기', () => execWordCmd('paste')),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '글꼴 · 문단 스타일' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn('bold', '굵게', () => execWordCmd('bold')),
          makeFmtBtn('italic', '기울임', () => execWordCmd('italic')),
          makeFmtBtn('underline', '밑줄', () => execWordCmd('underline')),
          makeFmtBtn('strike', '취소선', () => execWordCmd('strikeThrough')),
          makeFmtBtn(null, '제목 1', () => execWordCmd('formatBlock', 'H1')),
          makeFmtBtn(null, '제목 2', () => execWordCmd('formatBlock', 'H2')),
          makeFmtBtn(null, '본문', () => execWordCmd('formatBlock', 'P')),
          makeFmtBtn(null, '14pt', () => applyWordFontSize('14pt')),
          makeFmtBtn('alignLeft', '왼쪽', () => execWordCmd('justifyLeft')),
          makeFmtBtn('alignCenter', '가운데', () => execWordCmd('justifyCenter')),
          makeFmtBtn('alignRight', '오른쪽', () => execWordCmd('justifyRight')),
          makeFmtBtn('alignJustify', '양쪽', () => execWordCmd('justifyFull')),
          makeFmtBtn('listBullet', '글머리', () => execWordCmd('insertUnorderedList')),
          makeFmtBtn('listNumber', '번호', () => execWordCmd('insertOrderedList')),
          makeFmtBtn('indent', '들여쓰기', () => execWordCmd('indent')),
          makeFmtBtn('outdent', '내어쓰기', () => execWordCmd('outdent')),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '글자색 · 형광펜' }),
        makeSwatchRow('글자', ['#18201c', '#2b579a', '#1e6b40', '#dc2626', '#b45309', '#6d28d9', '#64748b'], (c) => execWordCmd('foreColor', c), '워드 글자색'),
        makeSwatchRow('형광', ['#fef08a', '#bbf7d0', '#bfdbfe', '#fecaca', '#e9d5ff', '#f3f4f6', '#ffffff'], (c) => execWordCmd('hiliteColor', c), '워드 형광펜'),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '삽입 · 페이지 설정' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn('grid', '표 삽입', () => { closeModal(); insertWordTable(); }),
          makeFmtBtn('image', '이미지', () => { closeModal(); insertWordImage(); }),
          makeFmtBtn('box', '강조 박스', () => { closeModal(); insertWordCalloutBox(); }),
          makeFmtBtn('minus', '구분선', () => { closeModal(); insertWordHR(); }),
          makeFmtBtn('pageBreak', '페이지 나누기', () => { closeModal(); insertWordPageBreak(); }),
          makeFmtBtn(null, '보통 여백', () => setWordPageMargin('normal')),
          makeFmtBtn(null, '좁은 여백', () => setWordPageMargin('narrow')),
          makeFmtBtn(null, '세로 용지', () => setWordPageOrientation('portrait')),
          makeFmtBtn(null, '가로 용지', () => setWordPageOrientation('landscape')),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '파일 · 검토 · 양식' }),
        el('div', { className: 'fmt-grid fmt-grid-2' }, [
          makeFmtBtn('filePlus', '새 파일 만들기', () => { closeModal(); createNewDocument(); }),
          makeFmtBtn('folderOpen', '문서 열기', () => { closeModal(); triggerGlobalFileOpen(); }),
          makeFmtBtn('download', '.doc 저장', () => { closeModal(); exportWordDoc(); }),
          makeFmtBtn('fileText', 'PDF 변환 저장', () => { closeModal(); window.NewtPdfStudio?.exportCurrentOfficeAsPdf(false); }),
          makeFmtBtn('printer', '인쇄 / PDF', () => { closeModal(); printWordDocument(); }),
          makeFmtBtn('fileText', '글자 수 확인', () => { closeModal(); alertWordCountReport(); }),
          makeFmtBtn('layers', '앱 전환 (X / W / P)', () => { closeModal(); toggleWaffleMenu(new Event('click')); }),
        ]),
        el('div', { style: 'margin-top:8px;' }, [
          makeFmtBtn('panelTop', 'PC 리본 펼치기 / 접기', () => { document.body.classList.toggle('force-desktop-ribbon'); closeModal(); }),
        ]),
        el('div', { className: 'fmt-section-title', style: 'margin-top:10px;', textContent: '워드 실무 양식' }),
        el('div', { className: 'fmt-grid fmt-grid-3' }, [
          makeFmtBtn(null, '기획 보고서', () => { loadWordTemplate('report'); closeModal(); }),
          makeFmtBtn(null, '회의록', () => { loadWordTemplate('minutes'); closeModal(); }),
          makeFmtBtn(null, '계약서', () => { loadWordTemplate('contract'); closeModal(); }),
        ]),
      ]));
      return;
    }

    if (activeMode === 'draft') {
      if (titleEl) titleEl.textContent = '기안 자동작성 도구';
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '계획서 · 내부기안 관리' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn('filePlus', '새 계획서', () => { closeModal(); window.NewtDraftPlanner?.createBlankDraft(true); }),
          makeFmtBtn('fileText', '예시 불러오기', () => { closeModal(); window.NewtDraftPlanner?.loadSample(); }),
          makeFmtBtn('copy', '서식 복사', () => { closeModal(); window.NewtDraftPlanner?.copyRichHtml('draft'); }),
          makeFmtBtn('layers', '요약/상세 전환', () => { closeModal(); window.NewtDraftPlanner?.toggleContentMode(); }),
          makeFmtBtn('plus', '붙임 포함 전환', () => { closeModal(); window.NewtDraftPlanner?.toggleAttachment(); }),
          makeFmtBtn('undo', '자동작성 복원', () => { closeModal(); window.NewtDraftPlanner?.restoreAutoDraft(); }),
          makeFmtBtn('download', '.doc 저장', () => { closeModal(); window.NewtDraftPlanner?.exportDoc('both'); }),
          makeFmtBtn('fileText', 'PDF 변환 저장', () => { closeModal(); window.NewtPdfStudio?.exportCurrentOfficeAsPdf(false); }),
          makeFmtBtn('printer', '인쇄 / PDF', () => { closeModal(); window.NewtDraftPlanner?.openExportModal(); }),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '공유 · 연동 · 설정' }),
        el('div', { className: 'fmt-grid fmt-grid-2' }, [
          makeFmtBtn('copyPlus', '모바일 공유 링크', () => { closeModal(); window.NewtDraftPlanner?.openShareModal(); }),
          makeFmtBtn('fileText', 'Word 탭으로 열기', () => { closeModal(); window.NewtDraftPlanner?.openInNewtWord('both'); }),
          makeFmtBtn('grid', '기관·결재 설정', () => { closeModal(); window.NewtDraftPlanner?.openSettingsModal(); }),
          makeFmtBtn('layers', '앱 전환 (X / W / P / 기안)', () => { closeModal(); toggleWaffleMenu(new Event('click')); }),
        ]),
      ]));
      return;
    }

    if (activeMode === 'ppt') {
      if (titleEl) titleEl.textContent = 'PowerPoint 슬라이드 도구';
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '실행 취소 · 슬라이드 관리' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn('undo', '취소', () => { if (typeof undoPpt === 'function') undoPpt(); }),
          makeFmtBtn('redo', '다시', () => { if (typeof redoPpt === 'function') redoPpt(); }),
          makeFmtBtn('plus', '새 슬라이드', () => { addPptSlide('titleContent'); fitMobilePptStage(); closeModal(); }),
          makeFmtBtn('copyPlus', '슬라이드 복제', () => { duplicatePptSlide(); fitMobilePptStage(); closeModal(); }),
          makeFmtBtn('arrowUp', '위로 이동', () => { if (typeof movePptSlide === 'function') movePptSlide(-1); fitMobilePptStage(); }),
          makeFmtBtn('arrowDown', '아래로 이동', () => { if (typeof movePptSlide === 'function') movePptSlide(1); fitMobilePptStage(); }),
          makeFmtBtn('trash', '슬라이드 삭제', () => { deletePptSlide(); fitMobilePptStage(); closeModal(); }),
          makeFmtBtn('play', '발표 시작', () => { closeModal(); startSlideShow(); }),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '슬라이드 레이아웃' }),
        el('div', { className: 'fmt-grid fmt-grid-3' }, [
          makeFmtBtn(null, '제목 슬라이드', () => { if (typeof applyPptSlideLayout === 'function') applyPptSlideLayout('title'); closeModal(); }),
          makeFmtBtn(null, '제목+내용', () => { if (typeof applyPptSlideLayout === 'function') applyPptSlideLayout('titleContent'); closeModal(); }),
          makeFmtBtn(null, '2단 비교', () => { if (typeof applyPptSlideLayout === 'function') applyPptSlideLayout('twoCol'); closeModal(); }),
          makeFmtBtn(null, '캡션 포함', () => { if (typeof applyPptSlideLayout === 'function') applyPptSlideLayout('caption'); closeModal(); }),
          makeFmtBtn(null, '빈 화면', () => { if (typeof applyPptSlideLayout === 'function') applyPptSlideLayout('blank'); closeModal(); }),
          makeFmtBtn(null, '슬라이드 숨김', () => { if (typeof toggleHidePptSlide === 'function') toggleHidePptSlide(); }),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '개체 · 도형 · 차트 삽입' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn('type', '텍스트', () => { addPptElement('text'); closeModal(); }),
          makeFmtBtn('box', '사각형', () => { addPptElement('box'); closeModal(); }),
          makeFmtBtn('box', '둥근 사각', () => { addPptElement('roundRect'); closeModal(); }),
          makeFmtBtn('circle', '원 / 타원', () => { addPptElement('circle'); closeModal(); }),
          makeFmtBtn('arrowRight', '화살표', () => { addPptElement('arrow'); closeModal(); }),
          makeFmtBtn('minus', '직선', () => { addPptElement('line'); closeModal(); }),
          makeFmtBtn('grid', '표 삽입', () => { addPptElement('table'); closeModal(); }),
          makeFmtBtn('barChart', '막대 차트', () => { addPptElement('chart'); closeModal(); }),
          makeFmtBtn('image', '이미지', () => { closeModal(); triggerPptImageUpload(); }),
          makeFmtBtn('fileText', '말풍선', () => { addPptElement('callout'); closeModal(); }),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '선택 개체 편집 · 순서 · 전환' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn('bold', '굵게', () => toggleSelectedPptBold()),
          makeFmtBtn('italic', '기울임', () => { if (typeof toggleSelectedPptProp === 'function') toggleSelectedPptProp('italic'); }),
          makeFmtBtn('underline', '밑줄', () => { if (typeof toggleSelectedPptProp === 'function') toggleSelectedPptProp('underline'); }),
          makeFmtBtn('strike', '취소선', () => { if (typeof toggleSelectedPptProp === 'function') toggleSelectedPptProp('strike'); }),
          makeFmtBtn(null, '글자 +4', () => nudgeSelectedPptFontSize(4)),
          makeFmtBtn(null, '글자 -4', () => nudgeSelectedPptFontSize(-4)),
          makeFmtBtn('listBullet', '글머리', () => { if (typeof togglePptBullets === 'function') togglePptBullets(); }),
          makeFmtBtn('copy', '개체 복제', () => { if (typeof duplicateSelectedPptElement === 'function') duplicateSelectedPptElement(); }),
          makeFmtBtn('alignLeft', '왼쪽', () => updateSelectedPptProp('align', 'left')),
          makeFmtBtn('alignCenter', '가운데', () => updateSelectedPptProp('align', 'center')),
          makeFmtBtn('alignRight', '오른쪽', () => updateSelectedPptProp('align', 'right')),
          makeFmtBtn('trash', '개체 삭제', () => { deleteSelectedPptElement(); closeModal(); }),
          makeFmtBtn('arrowUp', '맨 앞으로', () => { if (typeof reorderSelectedPptElement === 'function') reorderSelectedPptElement('front'); }),
          makeFmtBtn('arrowDown', '맨 뒤로', () => { if (typeof reorderSelectedPptElement === 'function') reorderSelectedPptElement('back'); }),
          makeFmtBtn(null, '가로 중앙', () => { if (typeof alignSelectedPptElement === 'function') alignSelectedPptElement('center'); }),
          makeFmtBtn(null, '세로 중앙', () => { if (typeof alignSelectedPptElement === 'function') alignSelectedPptElement('middle'); }),
        ]),
        el('div', { className: 'fmt-section-title', style: 'margin-top:10px;', textContent: '화면 전환 효과' }),
        el('div', { className: 'fmt-grid' }, [
          makeFmtBtn(null, '없음', () => { if (typeof setSlideTransition === 'function') setSlideTransition('none'); }),
          makeFmtBtn(null, '페이드', () => { if (typeof setSlideTransition === 'function') setSlideTransition('fade'); }),
          makeFmtBtn(null, '밀어내기', () => { if (typeof setSlideTransition === 'function') setSlideTransition('slide'); }),
          makeFmtBtn(null, '확대', () => { if (typeof setSlideTransition === 'function') setSlideTransition('zoom'); }),
        ]),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '색상 · 슬라이드 배경' }),
        makeSwatchRow('글자', ['#18201c', '#ffffff', '#b7472a', '#2b579a', '#1e6b40', '#d97706', '#6d28d9'], (c) => updateSelectedPptProp('color', c), 'PPT 글자색'),
        makeSwatchRow('채움', ['transparent', '#ffffff', '#0f172a', '#b7472a', '#2b579a', '#fef3c7', '#e8f3ec'], (c) => updateSelectedPptProp('bg', c), 'PPT 채움색'),
        makeSwatchRow('배경', ['#ffffff', '#f8fafc', '#0f172a', '#eff6ff', '#ecfdf5', '#fef2f2', '#f3e8ff', '#fef3c7'], (c) => changeSlideBackground(c), '슬라이드 배경'),
      ]));
      body.appendChild(el('div', {}, [
        el('div', { className: 'fmt-section-title', textContent: '파일 · 프레젠테이션 양식' }),
        el('div', { className: 'fmt-grid fmt-grid-2' }, [
          makeFmtBtn('filePlus', '새 파일 만들기', () => { closeModal(); createNewDocument(); }),
          makeFmtBtn('folderOpen', '.pptx 열기', () => { closeModal(); triggerGlobalFileOpen(); }),
          makeFmtBtn('download', '.pptx 저장', () => { closeModal(); exportPptxFile(); }),
          makeFmtBtn('fileText', 'PDF 변환 저장', () => { closeModal(); window.NewtPdfStudio?.exportCurrentOfficeAsPdf(false); }),
          makeFmtBtn('layers', '앱 전환 (X / W / P)', () => { closeModal(); toggleWaffleMenu(new Event('click')); }),
        ]),
        el('div', { style: 'margin-top:8px;' }, [
          makeFmtBtn('panelTop', 'PC 리본 펼치기 / 접기', () => { document.body.classList.toggle('force-desktop-ribbon'); closeModal(); }),
        ]),
        el('div', { className: 'fmt-section-title', style: 'margin-top:10px;', textContent: 'PPT 양식' }),
        el('div', { className: 'fmt-grid fmt-grid-2' }, [
          makeFmtBtn(null, '사업 제안서', () => { loadPptTemplateDeck('pitch'); fitMobilePptStage(); closeModal(); }),
          makeFmtBtn(null, '주간 업무보고', () => { loadPptTemplateDeck('weekly'); fitMobilePptStage(); closeModal(); }),
        ]),
      ]));
      return;
    }

    // Default: Excel Ribbon sheet
    if (titleEl) titleEl.textContent = 'Excel 서식 및 도구';
    body.appendChild(el('div', {}, [
      el('div', { className: 'fmt-section-title', textContent: '실행 취소 · 클립보드 · 행/열' }),
      el('div', { className: 'fmt-grid' }, [
        makeFmtBtn('undo', '취소', () => ExcelUndoManager.undo()),
        makeFmtBtn('redo', '다시', () => ExcelUndoManager.redo()),
        makeFmtBtn('copy', '복사', () => copyExcelCell()),
        makeFmtBtn('clipboard', '붙여넣기', () => { pasteExcelCell(); closeModal(); }),
        makeFmtBtn('rowPlus', '행 삽입', () => { insertExcelRowAtCursor(); closeModal(); }),
        makeFmtBtn('rowMinus', '행 삭제', () => { deleteExcelRowAtCursor(); closeModal(); }),
        makeFmtBtn('colPlus', '열 삽입', () => { insertExcelColAtCursor(); closeModal(); }),
        makeFmtBtn('scissors', '잘라내기', () => { cutExcelCell(); closeModal(); }),
      ]),
    ]));
    body.appendChild(el('div', {}, [
      el('div', { className: 'fmt-section-title', textContent: '글꼴 · 정렬 · 줄바꿈' }),
      el('div', { className: 'fmt-grid' }, [
        makeFmtBtn('bold', '굵게', () => formatSelectedExcelCells('bold')),
        makeFmtBtn('italic', '기울임', () => formatSelectedExcelCells('italic')),
        makeFmtBtn('underline', '밑줄', () => formatSelectedExcelCells('underline')),
        makeFmtBtn('grid', '테두리', () => formatSelectedExcelCells('border')),
        makeFmtBtn('alignLeft', '왼쪽', () => formatSelectedExcelCells('align', 'left')),
        makeFmtBtn('alignCenter', '가운데', () => formatSelectedExcelCells('align', 'center')),
        makeFmtBtn('alignRight', '오른쪽', () => formatSelectedExcelCells('align', 'right')),
        makeFmtBtn('wrapText', '줄바꿈', () => formatSelectedExcelCells('wrapText')),
        makeFmtBtn(null, '10pt', () => formatSelectedExcelCells('fontSize', '10pt')),
        makeFmtBtn(null, '12pt', () => formatSelectedExcelCells('fontSize', '12pt')),
        makeFmtBtn(null, '14pt', () => formatSelectedExcelCells('fontSize', '14pt')),
        makeFmtBtn('eraser', '서식 지움', () => formatSelectedExcelCells('clearStyle')),
      ]),
    ]));
    body.appendChild(el('div', {}, [
      el('div', { className: 'fmt-section-title', textContent: '표시 형식 · 색상' }),
      el('div', { className: 'fmt-grid' }, [
        makeFmtBtn(null, '₩ 통화', () => applyExcelNumberPreset('currency')),
        makeFmtBtn(null, '% 비율', () => applyExcelNumberPreset('percent')),
        makeFmtBtn(null, '1,000', () => applyExcelNumberPreset('comma')),
        makeFmtBtn(null, '일반', () => applyExcelNumberPreset('plain')),
      ]),
      makeSwatchRow('배경', ['#ffffff', '#e8f3ec', '#fef3c7', '#fee2e2', '#dbeafe', '#eef2ff', '#f3f4f6'], (col) => formatSelectedExcelCells('bg', col), '배경색'),
      makeSwatchRow('글자', ['#18201c', '#1e6b40', '#1d4ed8', '#dc2626', '#b45309', '#6d28d9', '#ffffff'], (col) => formatSelectedExcelCells('color', col), '글자색'),
    ]));
    body.appendChild(el('div', {}, [
      el('div', { className: 'fmt-section-title', textContent: '수식 · 데이터 (리본 도구)' }),
      el('div', { className: 'fmt-grid' }, [
        makeFmtBtn('sigma', '자동 합계', () => { closeModal(); insertExcelFunction('SUM'); }),
        makeFmtBtn('sparkles', '함수 (fx)', () => { closeModal(); openFunctionWizardModal(); }),
        makeFmtBtn('calendar', '오늘 날짜', () => { insertTodayInExcel(); closeModal(); }),
        makeFmtBtn('grid', '눈금선', () => toggleExcelGridlines()),
        makeFmtBtn('sortAsc', '오름차순', () => { sortExcelColumn('asc'); closeModal(); }),
        makeFmtBtn('sortDesc', '내림차순', () => { sortExcelColumn('desc'); closeModal(); }),
        makeFmtBtn('plus', '+10행', () => { addExcelRows(10); closeModal(); }),
        makeFmtBtn('sheetPlus', '시트 추가', () => { addNewExcelSheet(); closeModal(); }),
      ]),
    ]));
    body.appendChild(el('div', {}, [
      el('div', { className: 'fmt-section-title', textContent: '파일 · 실무 양식 · 앱' }),
      el('div', { className: 'fmt-grid fmt-grid-2' }, [
        makeFmtBtn('filePlus', '새 파일 만들기', () => { closeModal(); createNewDocument(); }),
        makeFmtBtn('folderOpen', '엑셀/문서 열기', () => { closeModal(); triggerGlobalFileOpen(); }),
        makeFmtBtn('download', '.xlsx 저장', () => { closeModal(); exportExcelXLSX(); }),
        makeFmtBtn('fileText', 'PDF 변환 저장', () => { closeModal(); window.NewtPdfStudio?.exportCurrentOfficeAsPdf(false); }),
        makeFmtBtn('fileText', 'CSV 저장', () => { closeModal(); exportExcelCSV(); }),
        makeFmtBtn('layers', '앱 전환 (X / W / P)', () => { closeModal(); toggleWaffleMenu(new Event('click')); }),
        makeFmtBtn('panelTop', 'PC 리본 펼치기', () => { document.body.classList.toggle('force-desktop-ribbon'); closeModal(); }),
      ]),
      el('div', { className: 'fmt-section-title', style: 'margin-top:10px;', textContent: '실무 양식 바로 불러오기' }),
      el('div', { className: 'fmt-grid' }, [
        makeFmtBtn(null, '가계부', () => { loadExcelSample('budget'); closeModal(); }),
        makeFmtBtn(null, '거래명세', () => { loadExcelSample('invoice'); closeModal(); }),
        makeFmtBtn(null, '복리계산', () => { loadExcelSample('calc'); closeModal(); }),
        makeFmtBtn(null, '함수데모', () => { loadExcelSample('formulas'); closeModal(); }),
      ]),
    ]));
  }

  function fitMobilePptStage() {
    const stage = document.getElementById('pptSlideStage');
    const wrapper = document.querySelector('.ppt-stage-wrapper');
    if (!stage || !wrapper) return;
    if (window.innerWidth <= 768) {
      const availW = Math.max(200, wrapper.clientWidth - 16);
      const availH = Math.max(120, wrapper.clientHeight - 16);
      const scale = Math.min(1, availW / 960, availH / 540);
      stage.style.transform = `scale(${scale.toFixed(4)})`;
    } else {
      const z = (typeof workspaceZoom === 'number' ? workspaceZoom : 100) / 100;
      stage.style.transform = `scale(${z})`;
    }
  }

  function updateThemeColorMeta(mode) {
    const colors = { excel: '#217346', word: '#2b579a', ppt: '#b7472a', draft: '#1e3a5f', pdf: '#c62828', slides: '#4f46e5' };
    const meta = document.querySelector('meta[name="theme-color"]');
    if (meta && colors[mode]) meta.setAttribute('content', colors[mode]);
  }

  function wireControls() {
    document.getElementById('cloudSyncBtn')?.addEventListener('click', () => {
      openOverlay('cloudDocsModal');
      OfficeHubAPI.renderDocsModal();
    });
    document.getElementById('mobileRibbonToggleBtn')?.addEventListener('click', () => {
      renderFormatSheetForMode(typeof currentMode !== 'undefined' ? currentMode : 'excel');
      openOverlay('officeFormatModal');
    });
    document.getElementById('openRowFormBtn')?.addEventListener('click', () => {
      OfficeRowForm.open('add');
    });

    const formulaInput = document.getElementById('excelFormulaInput');
    if (formulaInput) {
      formulaInput.addEventListener('focus', () => OfficeQuickInput.show());
      formulaInput.addEventListener('blur', () => OfficeQuickInput.scheduleHide());
    }
    document.addEventListener('focusin', (e) => {
      if (e.target?.classList?.contains('excel-cell-editor')) OfficeQuickInput.show();
    });
    document.addEventListener('focusout', (e) => {
      if (e.target?.classList?.contains('excel-cell-editor')) OfficeQuickInput.scheduleHide();
    });

    window.addEventListener('newoffice:dirty', () => {
      OfficeHubAPI.scheduleAutoSync();
    });
    window.addEventListener('newoffice:modechange', (e) => {
      const mode = e.detail?.mode || 'excel';
      if (mode !== 'excel') {
        OfficeAIChat.toggleDrawer(false);
        document.getElementById('officeQuickBar')?.classList.remove('open');
      }
      renderFormatSheetForMode(mode);
      updateThemeColorMeta(mode);
      if (mode === 'ppt') {
        requestAnimationFrame(() => fitMobilePptStage());
        setTimeout(fitMobilePptStage, 120);
      }
      requestAnimationFrame(() => OfficePinchZoom.attach());
      syncViewportMetrics();
    });

    // Dynamic viewport & dock height tracking for soft keyboard harmony
    syncViewportMetrics();
    if (window.visualViewport) {
      window.visualViewport.addEventListener('resize', syncViewportMetrics);
      window.visualViewport.addEventListener('scroll', syncViewportMetrics);
    }
    window.addEventListener('resize', () => {
      syncViewportMetrics();
      if (typeof currentMode !== 'undefined' && currentMode === 'ppt') fitMobilePptStage();
    });
    const dock = document.getElementById('officeAiDock');
    if (dock && typeof ResizeObserver !== 'undefined') {
      new ResizeObserver(syncViewportMetrics).observe(dock);
    }

    // Register Service Worker, force update check, and auto-reload once on new SW activation
    if ('serviceWorker' in navigator && (window.location.protocol === 'https:' || window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1')) {
      navigator.serviceWorker.addEventListener('controllerchange', () => {
        const key = 'newtoffice_sw_reloaded_v30';
        try {
          if (!sessionStorage.getItem(key)) {
            sessionStorage.setItem(key, '1');
            window.location.reload();
          }
        } catch (_) {}
      });
      navigator.serviceWorker.register('./sw.js').then((reg) => {
        if (reg && typeof reg.update === 'function') reg.update().catch(() => {});
      }).catch(() => {});
    }

    // Two-finger pinch-to-zoom & trackpad Ctrl+wheel zoom
    OfficePinchZoom.attach();
  }

  /* ==================== 10. PINCH-TO-ZOOM & ZOOM HUD ==================== */
  const OfficePinchZoom = {
    isPinching: false,
    lastPinchEndTs: 0,
    startDist: 0,
    startZoom: 100,
    anchorX: 0,
    anchorY: 0,
    pendingZoom: null,
    pendingMidX: 0,
    pendingMidY: 0,
    pendingContainer: null,
    rafId: 0,
    hudTimer: null,
    hudEl: null,

    shouldIgnoreTap() {
      return this.isPinching || (Date.now() - this.lastPinchEndTs < 240);
    },

    ensureHud() {
      if (this.hudEl) return this.hudEl;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.id = 'officeZoomHud';
      btn.className = 'office-zoom-hud';
      btn.title = '탭하여 100%로 초기화';
      btn.setAttribute('aria-label', '확대 배율 초기화');
      btn.addEventListener('click', () => {
        if (typeof setWorkspaceZoom === 'function') {
          setWorkspaceZoom(100);
          this.showHud(100, 1100);
        }
      });
      document.body.appendChild(btn);
      this.hudEl = btn;
      return btn;
    },

    showHud(zoomVal, hideAfterMs = 2000) {
      const hud = this.ensureHud();
      const z = Math.round(Number(zoomVal) || 100);
      hud.textContent = z === 100 ? '100%' : `${z}% · 초기화`;
      hud.classList.add('open');
      clearTimeout(this.hudTimer);
      this.hudTimer = setTimeout(() => {
        hud.classList.remove('open');
      }, hideAfterMs);
    },

    _touchMetrics(touches, container) {
      const rect = container.getBoundingClientRect();
      const dx = touches[1].clientX - touches[0].clientX;
      const dy = touches[1].clientY - touches[0].clientY;
      const dist = Math.hypot(dx, dy);
      const midX = (touches[0].clientX + touches[1].clientX) / 2 - rect.left;
      const midY = (touches[0].clientY + touches[1].clientY) / 2 - rect.top;
      return { dist, midX, midY };
    },

    _applyZoomAnchored(container, nextZoom, midX, midY, anchorX, anchorY) {
      const clamped = Math.max(40, Math.min(200, Math.round(nextZoom)));
      if (typeof setWorkspaceZoom === 'function') {
        setWorkspaceZoom(clamped);
      }
      if (container.id === 'excelGridWrapper' || container.id === 'wordScrollContainer' || container.id === 'pdfCanvasScroll') {
        const s = clamped / 100;
        container.scrollLeft = Math.max(0, anchorX * s - midX);
        container.scrollTop = Math.max(0, anchorY * s - midY);
      }
      this.showHud(clamped, 2200);
    },

    _bindContainer(container) {
      if (!container || container.dataset.pinchBound === '1') return;
      container.dataset.pinchBound = '1';

      container.addEventListener('touchstart', (e) => {
        if (e.touches.length !== 2) return;
        const { dist, midX, midY } = this._touchMetrics(e.touches, container);
        if (dist < 10) return;
        this.isPinching = true;
        this.startDist = dist;
        this.startZoom = typeof workspaceZoom === 'number' ? workspaceZoom : 100;
        const s = this.startZoom / 100;
        this.anchorX = (container.scrollLeft + midX) / s;
        this.anchorY = (container.scrollTop + midY) / s;
        e.preventDefault();
      }, { passive: false });

      container.addEventListener('touchmove', (e) => {
        if (!this.isPinching || e.touches.length !== 2 || !this.startDist) return;
        e.preventDefault();
        const { dist, midX, midY } = this._touchMetrics(e.touches, container);
        const ratio = dist / this.startDist;
        this.pendingZoom = Math.max(40, Math.min(200, Math.round(this.startZoom * ratio)));
        this.pendingMidX = midX;
        this.pendingMidY = midY;
        this.pendingContainer = container;

        if (!this.rafId) {
          this.rafId = window.requestAnimationFrame(() => {
            this.rafId = 0;
            if (this.pendingContainer && this.pendingZoom !== null) {
              this._applyZoomAnchored(
                this.pendingContainer,
                this.pendingZoom,
                this.pendingMidX,
                this.pendingMidY,
                this.anchorX,
                this.anchorY
              );
            }
          });
        }
      }, { passive: false });

      const finishPinch = (e) => {
        if (this.isPinching && (!e.touches || e.touches.length < 2)) {
          this.isPinching = false;
          this.lastPinchEndTs = Date.now();
          this.startDist = 0;
          if (this.rafId) {
            window.cancelAnimationFrame(this.rafId);
            this.rafId = 0;
          }
          if (this.pendingContainer && this.pendingZoom !== null) {
            this._applyZoomAnchored(
              this.pendingContainer,
              this.pendingZoom,
              this.pendingMidX,
              this.pendingMidY,
              this.anchorX,
              this.anchorY
            );
            this.pendingZoom = null;
          }
        }
      };
      container.addEventListener('touchend', finishPinch, { passive: true });
      container.addEventListener('touchcancel', finishPinch, { passive: true });

      // Trackpad pinch & Ctrl/Meta + mouse wheel zoom on desktop browsers
      container.addEventListener('wheel', (e) => {
        if (!e.ctrlKey && !e.metaKey) return;
        e.preventDefault();
        const rect = container.getBoundingClientRect();
        const curZoom = typeof workspaceZoom === 'number' ? workspaceZoom : 100;
        const midX = e.clientX - rect.left;
        const midY = e.clientY - rect.top;
        const s = curZoom / 100;
        const anchorX = (container.scrollLeft + midX) / s;
        const anchorY = (container.scrollTop + midY) / s;
        let nextZoom;
        if (Math.abs(e.deltaY) >= 40) {
          nextZoom = curZoom + (e.deltaY < 0 ? 10 : -10);
        } else {
          const delta = Math.max(-15, Math.min(15, -e.deltaY * 0.5));
          nextZoom = curZoom + delta;
        }
        this._applyZoomAnchored(container, nextZoom, midX, midY, anchorX, anchorY);
      }, { passive: false });
    },

    attach() {
      this.ensureHud();
      this._bindContainer(document.getElementById('excelGridWrapper'));
      this._bindContainer(document.getElementById('wordScrollContainer'));
      this._bindContainer(document.querySelector('.ppt-center-column'));
      this._bindContainer(document.getElementById('pdfCanvasScroll'));
      this._bindContainer(document.getElementById('hsStageScroll'));
      this._bindContainer(document.getElementById('draftRightScroll'));
    },
  };
  window.OfficePinchZoom = OfficePinchZoom;

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', () => {
      buildSuiteDOM();
      wireControls();
    });
  } else {
    buildSuiteDOM();
    wireControls();
  }
})(typeof globalThis !== 'undefined' ? globalThis : window);
