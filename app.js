/* ============================================================================
 * Microsoft 365 Authentic Web Office Suite — Excel · Word · PowerPoint
 * Instant Native 0ms Render Engine + Ribbon Commands + Status Bar
 * ============================================================================ */

let currentMode = 'excel'; // 'excel' | 'word' | 'ppt'
let activeRibbonTab = 'home'; // 'home' | 'insert' | 'layout' | 'special' | 'templates'
let workspaceZoom = 100;

// ==================== EXCEL STATE ====================
let excelSheets = [];
let activeSheetIdx = 0;
let selectedRow = 0;
let selectedCol = 0;
let editingCellInput = null;
let excelClipboard = null;
let showExcelGridlines = true;
let showExcelHeaders = true;
let freezeExcelTopRow = false;
let excelShowFormulas = false;
let excelFilterEnabled = false;
let excelFilterCol = -1;
let excelFilterValue = '';
let excelFormatPainterStyle = null;

// ==================== PPT STATE ====================
let pptDeck = [];
let currentSlideIndex = 0;
let selectedElementId = null;
let presentationIndex = 0;
let pptUndoStack = [];
let pptRedoStack = [];
let pptClipboard = null;
let pptShowSlideNumbers = false;
let pptFooterText = '';
let pptAspectRatio = '16:9';
let pptPresenterTimerId = null;
let pptPresenterStartTs = 0;
let pptLaserMode = false;
let pptShowPresNotes = false;

// ==================== FIND & REPLACE STATE ====================
let findReplaceMode = 'excel';
let findReplaceCursor = { r: 0, c: -1, wordIdx: 0 };

// LocalStorage Keys
const STORAGE_KEYS = {
  TITLE: 'newt_office_doc_title_v3',
  EXCEL_DATA: 'newt_office_excel_v3',
  WORD_HTML: 'newt_office_word_v3',
  PPT_DECK: 'newt_office_ppt_v3',
  RIBBON_COLLAPSED: 'newt_office_ribbon_collapsed_v1'
};

/* ==================== INITIALIZATION ==================== */
window.addEventListener('DOMContentLoaded', () => {
  const savedTitle = localStorage.getItem(STORAGE_KEYS.TITLE);
  if (savedTitle) {
    document.getElementById('docTitleInput').value = savedTitle;
  }
  document.getElementById('docTitleInput').addEventListener('input', (e) => {
    localStorage.setItem(STORAGE_KEYS.TITLE, e.target.value.trim() || '문서1');
    markAutoSaved();
  });

  document.getElementById('globalFileInput').addEventListener('change', handleGlobalFileOpen);

  // Close waffle menu when clicking outside
  window.addEventListener('click', (e) => {
    const dd = document.getElementById('waffleDropdown');
    if (dd && !dd.classList.contains('hidden')) {
      if (!e.target.closest('#waffleDropdown') && !e.target.closest('.waffle-btn')) {
        dd.classList.add('hidden');
      }
    }
  });

  // Initialize 3 Engines Instantly + Draft Auto-Generator
  initExcelEngine();
  initWordEngine();
  initPptEngine();
  if (window.NewtDraftPlanner && typeof window.NewtDraftPlanner.init === 'function') {
    window.NewtDraftPlanner.init();
  }
  if (window.NewtPdfStudio && typeof window.NewtPdfStudio.init === 'function') {
    window.NewtPdfStudio.init();
  }
  if (window.NewtHtmlSlides && typeof window.NewtHtmlSlides.init === 'function') {
    window.NewtHtmlSlides.init();
  }

  // Open draft/pdf/slides mode automatically via ?mode=... or shared #doc=... link
  const params = new URLSearchParams(window.location.search);
  if (params.get('mode') === 'draft' || (window.location.hash || '').startsWith('#doc=')) {
    switchOfficeMode('draft');
  } else if (params.get('mode') === 'pdf') {
    switchOfficeMode('pdf');
  } else if (params.get('mode') === 'slides') {
    switchOfficeMode('slides');
  }

  // Restore saved ribbon collapse state
  try {
    if (localStorage.getItem(STORAGE_KEYS.RIBBON_COLLAPSED) === '1') {
      setRibbonCollapsed(true, false);
    }
  } catch (_) {}

  // Global keyboard handler
  window.addEventListener('keydown', handleGlobalKeyDown);
});

function showToast(msg) {
  const toast = document.getElementById('officeToast');
  toast.textContent = msg;
  toast.classList.remove('hidden');
  clearTimeout(window.__toastTimer);
  window.__toastTimer = setTimeout(() => {
    toast.classList.add('hidden');
  }, 2500);
}

function markAutoSaved() {
  const badge = document.getElementById('autoSaveBadge');
  if (!badge) return;
  const now = new Date();
  badge.textContent = `· 저장됨 (${now.toTimeString().slice(0, 5)})`;
}

function getCleanDocTitle() {
  const val = document.getElementById('docTitleInput').value.trim();
  return val || '문서1';
}

function triggerGlobalFileOpen() {
  document.getElementById('globalFileInput').click();
}

function toggleWaffleMenu(e) {
  e.stopPropagation();
  document.getElementById('waffleDropdown').classList.toggle('hidden');
}

function closeWaffleMenu() {
  document.getElementById('waffleDropdown').classList.add('hidden');
}

function openFileBackstage() {
  document.getElementById('fileBackstageModal').classList.remove('hidden');
}

function closeFileBackstage() {
  document.getElementById('fileBackstageModal').classList.add('hidden');
}

function handleUndo() {
  if (currentMode === 'excel' && window.ExcelUndoManager) {
    window.ExcelUndoManager.undo();
  } else if (currentMode === 'word') {
    execWordCmd('undo');
  } else if (currentMode === 'ppt') {
    undoPpt();
  } else if (currentMode === 'slides' && window.NewtHtmlSlides) {
    window.NewtHtmlSlides.undo();
  } else {
    document.execCommand('undo');
  }
}

function handleRedo() {
  if (currentMode === 'excel' && window.ExcelUndoManager) {
    window.ExcelUndoManager.redo();
  } else if (currentMode === 'word') {
    execWordCmd('redo');
  } else if (currentMode === 'ppt') {
    redoPpt();
  } else if (currentMode === 'slides' && window.NewtHtmlSlides) {
    window.NewtHtmlSlides.redo();
  } else {
    document.execCommand('redo');
  }
}

/* ==================== RIBBON & APP MODE SWITCHING ==================== */
function switchOfficeMode(mode) {
  currentMode = mode;

  // 1. Body Theme Class (MS Excel Green / MS Word Blue / MS PPT Orange / Draft Navy / PDF Red / Slides Indigo)
  document.body.classList.remove('theme-excel', 'theme-word', 'theme-ppt', 'theme-draft', 'theme-pdf', 'theme-slides');
  document.body.classList.add(`theme-${mode}`);

  // 2. Titlebar App Brand & Chip Active State
  const brandEl = document.getElementById('msAppBrandName');
  const extEl = document.getElementById('docExtBadge');
  const dlLabel = document.getElementById('downloadBtnLabel');
  const layoutTabLabel = document.getElementById('layoutTabLabel');
  const specialTabLabel = document.getElementById('specialTabLabel');

  document.querySelectorAll('.app-switch-chip').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.mode === mode);
  });

  // 3. Switch Active App Ribbon Group
  document.querySelectorAll('.app-ribbon-group').forEach((grp) => {
    grp.classList.toggle('active', grp.dataset.appRibbon === mode);
  });

  // 4. Switch Workspace View
  document.querySelectorAll('.office-view').forEach((sec) => {
    sec.classList.remove('active');
  });
  document.getElementById(`view-${mode}`).classList.add('active');

  if (mode === 'excel') {
    brandEl.textContent = 'Excel';
    extEl.textContent = '.xlsx';
    dlLabel.textContent = '.xlsx 저장';
    layoutTabLabel.textContent = '페이지 레이아웃';
    specialTabLabel.textContent = '수식 및 데이터';
    renderExcelWorkspace();
  } else if (mode === 'word') {
    brandEl.textContent = 'Word';
    extEl.textContent = '.doc';
    dlLabel.textContent = '.doc 저장';
    layoutTabLabel.textContent = '레이아웃';
    specialTabLabel.textContent = '검토 및 인쇄';
    updateWordCounters();
    requestAnimationFrame(() => updateWordPageGuides());
  } else if (mode === 'ppt') {
    brandEl.textContent = 'PowerPoint';
    extEl.textContent = '.pptx';
    dlLabel.textContent = '.pptx 저장';
    layoutTabLabel.textContent = '디자인';
    specialTabLabel.textContent = '전환 · 쇼';
    renderPptWorkspace();
  } else if (mode === 'draft') {
    brandEl.textContent = '기안';
    extEl.textContent = '.doc';
    dlLabel.textContent = '.doc 저장';
    layoutTabLabel.textContent = '양식 설정';
    specialTabLabel.textContent = '출력 및 공유';
    const readyEl = document.getElementById('statusReadyText');
    const ctxEl = document.getElementById('statusContextInfo');
    const metEl = document.getElementById('statusMetricsText');
    if (readyEl) readyEl.textContent = '자동작성 준비';
    if (ctxEl) ctxEl.textContent = '보물섬 그룹홈 · 프로그램 계획서 ↔ 내부기안';
    if (metEl) metEl.textContent = '실시간 동기화';
    if (window.NewtDraftPlanner && typeof window.NewtDraftPlanner.onEnterMode === 'function') {
      window.NewtDraftPlanner.onEnterMode();
    }
  } else if (mode === 'pdf') {
    brandEl.textContent = 'PDF';
    extEl.textContent = '.pdf';
    dlLabel.textContent = '.pdf 저장';
    layoutTabLabel.textContent = '보기 및 검색';
    specialTabLabel.textContent = 'AI 및 변환';
    if (window.NewtPdfStudio && typeof window.NewtPdfStudio.onEnterMode === 'function') {
      window.NewtPdfStudio.onEnterMode();
    }
  } else if (mode === 'slides') {
    brandEl.textContent = 'HTML Slides';
    extEl.textContent = '.html';
    dlLabel.textContent = '.html 저장';
    layoutTabLabel.textContent = '테마 디자인';
    specialTabLabel.textContent = '발표 · 보기';
    if (window.NewtHtmlSlides && typeof window.NewtHtmlSlides.onEnterMode === 'function') {
      window.NewtHtmlSlides.onEnterMode();
    }
  }

  if (mode !== 'slides' && activeRibbonTab === 'tools') {
    activeRibbonTab = 'home';
  }

  // Ensure current ribbon tab panel is shown
  switchRibbonTab(activeRibbonTab);
  window.dispatchEvent(new CustomEvent('newoffice:modechange', { detail: { mode } }));
}

function setRibbonCollapsed(collapsed, persist = true) {
  const isCollapsed = Boolean(collapsed);
  document.body.classList.toggle('ribbon-collapsed', isCollapsed);
  const btn = document.getElementById('ribbonCollapseBtn');
  if (btn) {
    btn.setAttribute('aria-expanded', isCollapsed ? 'false' : 'true');
    btn.setAttribute('aria-label', isCollapsed ? '리본 메뉴 펼치기' : '리본 메뉴 접기');
    btn.setAttribute('title', isCollapsed ? '리본 메뉴 펼치기 (Ctrl+F1)' : '리본 메뉴 접기/펼치기 (Ctrl+F1)');
    const lbl = btn.querySelector('.ribbon-collapse-label');
    if (lbl) lbl.textContent = isCollapsed ? '펼치기' : '접기';
  }
  if (persist) {
    try {
      localStorage.setItem(STORAGE_KEYS.RIBBON_COLLAPSED, isCollapsed ? '1' : '0');
    } catch (_) {}
  }
  requestAnimationFrame(() => window.dispatchEvent(new Event('resize')));
}

function toggleRibbonDeck() {
  setRibbonCollapsed(!document.body.classList.contains('ribbon-collapsed'), true);
}

function switchRibbonTab(tabName, fromUserClick = false) {
  activeRibbonTab = tabName;
  if (fromUserClick && document.body.classList.contains('ribbon-collapsed')) {
    setRibbonCollapsed(false, true);
  }

  document.querySelectorAll('.ribbon-tab').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.rtab === tabName);
  });

  // Shared templates panel vs app-specific panel
  const sharedPanel = document.querySelector('.shared-templates-panel');
  const activeAppGroup = document.querySelector(`.app-ribbon-group[data-app-ribbon="${currentMode}"]`);

  if (tabName === 'templates') {
    document.querySelectorAll('.app-ribbon-group').forEach((g) => g.classList.remove('active'));
    if (sharedPanel) sharedPanel.classList.add('active');
  } else {
    if (sharedPanel) sharedPanel.classList.remove('active');
    document.querySelectorAll('.app-ribbon-group').forEach((g) => {
      g.classList.toggle('active', g.dataset.appRibbon === currentMode);
    });
    if (activeAppGroup) {
      activeAppGroup.querySelectorAll('.ribbon-panel').forEach((p) => {
        p.classList.toggle('active', p.dataset.rpanel === tabName);
      });
    }
  }
}

/* ==================== WORKSPACE ZOOM SLIDER ==================== */
function setWorkspaceZoom(val) {
  workspaceZoom = Math.max(40, Math.min(200, Math.round(Number(val) || 100)));
  const slider = document.getElementById('workspaceZoomSlider');
  const label = document.getElementById('workspaceZoomLabel');
  if (slider) slider.value = workspaceZoom;
  if (label) label.textContent = `${workspaceZoom}%`;

  const scale = workspaceZoom / 100;
  const excelTable = document.getElementById('excelGridTable');
  const wordStage = document.getElementById('wordPagesStage');
  const wordPage = document.getElementById('wordPageEditor');
  const pptStage = document.getElementById('pptSlideStage');

  if (excelTable) {
    excelTable.style.zoom = `${workspaceZoom}%`;
  }
  if (wordStage) {
    wordStage.style.zoom = `${workspaceZoom}%`;
    if (wordPage) {
      wordPage.style.zoom = '';
      wordPage.style.transform = '';
    }
    if (typeof updateWordPageGuides === 'function') updateWordPageGuides();
  } else if (wordPage) {
    wordPage.style.zoom = `${workspaceZoom}%`;
    wordPage.style.transform = '';
  }
  if (pptStage) {
    pptStage.style.transform = `scale(${scale})`;
  }
  if (currentMode === 'draft' && window.NewtDraftPlanner && typeof window.NewtDraftPlanner.setExternalZoom === 'function') {
    window.NewtDraftPlanner.setExternalZoom(workspaceZoom);
  } else if (currentMode === 'pdf' && window.NewtPdfStudio && typeof window.NewtPdfStudio.setExternalZoom === 'function') {
    window.NewtPdfStudio.setExternalZoom(workspaceZoom);
  } else if (currentMode === 'slides' && window.NewtHtmlSlides && typeof window.NewtHtmlSlides.setExternalZoom === 'function') {
    window.NewtHtmlSlides.setExternalZoom(workspaceZoom);
  }
  window.dispatchEvent(new CustomEvent('newoffice:zoomchange', { detail: { zoom: workspaceZoom } }));
}

function adjustWorkspaceZoom(delta) {
  setWorkspaceZoom(workspaceZoom + delta);
}

function downloadCurrentDocument() {
  if (currentMode === 'excel') exportExcelXLSX();
  else if (currentMode === 'word') exportWordDoc();
  else if (currentMode === 'ppt') exportPptxFile();
  else if (currentMode === 'draft' && window.NewtDraftPlanner) window.NewtDraftPlanner.exportDoc('both');
  else if (currentMode === 'pdf' && window.NewtPdfStudio) window.NewtPdfStudio.downloadPdf();
  else if (currentMode === 'slides' && window.NewtHtmlSlides) window.NewtHtmlSlides.exportHtml();
}

function createNewDocument() {
  const unlinkCloud = () => {
    if (window.OfficeHubAPI) {
      window.OfficeHubAPI.setDocId('');
      window.OfficeHubAPI.setCloudBtnState('', '클라우드');
    }
    if (window.OfficeAIChat && typeof window.OfficeAIChat.clearPreview === 'function') {
      window.OfficeAIChat.clearPreview();
    }
  };
  const setDocTitle = (name) => {
    const titleEl = document.getElementById('docTitleInput');
    if (titleEl) titleEl.value = name;
    try { localStorage.setItem(STORAGE_KEYS.TITLE, name); } catch (_) {}
  };

  if (currentMode === 'excel') {
    if (!confirm('현재 시트를 비우고 새 빈 엑셀 통합 문서를 만드시겠습니까?')) return;
    if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
    unlinkCloud();
    excelSheets = [createBlankExcelSheet('Sheet1', 40, 15)];
    activeSheetIdx = 0;
    selectedRow = 0;
    selectedCol = 0;
    setDocTitle('새_통합문서');
    setWorkspaceZoom(100);
    invalidateHyperFormulaCache();
    saveExcelState();
    renderExcelWorkspace();
    showToast('새 Excel 통합 문서가 생성되었습니다.');
  } else if (currentMode === 'word') {
    if (!confirm('현재 워드 문서를 비우고 새 문서를 작성하시겠습니까?')) return;
    unlinkCloud();
    setDocTitle('새_문서');
    document.getElementById('wordPageEditor').innerHTML =
      '<h1>새 문서 제목</h1><p>여기에 본문 내용을 입력하세요...</p>';
    saveWordState();
    updateWordCounters();
    showToast('새 Word 문서가 생성되었습니다.');
  } else if (currentMode === 'ppt') {
    if (!confirm('현재 슬라이드를 초기화하고 새 프레젠테이션을 만드시겠습니까?')) return;
    unlinkCloud();
    setDocTitle('새_프레젠테이션');
    pptDeck = [createDefaultTitleSlide()];
    currentSlideIndex = 0;
    selectedElementId = null;
    savePptState();
    renderPptWorkspace();
    showToast('새 PowerPoint 프레젠테이션이 생성되었습니다.');
  } else if (currentMode === 'pdf' && window.NewtPdfStudio) {
    unlinkCloud();
    window.NewtPdfStudio.createBlankPdf();
  } else if (currentMode === 'slides' && window.NewtHtmlSlides) {
    unlinkCloud();
    window.NewtHtmlSlides.createNewDeck();
  } else if (currentMode === 'draft' && window.NewtDraftPlanner) {
    window.NewtDraftPlanner.createBlankDraft(true);
  }
}

/* ============================================================================
 * 1. NATIVE INSTANT EXCEL ENGINE
 * ============================================================================ */
function colIdxToName(c) {
  let name = '';
  let n = c;
  while (n >= 0) {
    name = String.fromCharCode((n % 26) + 65) + name;
    n = Math.floor(n / 26) - 1;
  }
  return name;
}

function colNameToIdx(letters) {
  let col = 0;
  const up = letters.toUpperCase();
  for (let i = 0; i < up.length; i++) {
    col = col * 26 + (up.charCodeAt(i) - 64);
  }
  return col - 1;
}

function cellCoordToAddr(r, c) {
  return `${colIdxToName(c)}${r + 1}`;
}

function addrToCellCoord(addr) {
  const m = String(addr).trim().match(/^([A-Za-z]+)(\d+)$/);
  if (!m) return null;
  return {
    c: colNameToIdx(m[1]),
    r: parseInt(m[2], 10) - 1
  };
}

function createBlankExcelSheet(name = 'Sheet1', rows = 40, cols = 15) {
  return {
    name,
    rows,
    cols,
    cells: {}
  };
}

function initExcelEngine() {
  const saved = localStorage.getItem(STORAGE_KEYS.EXCEL_DATA);
  if (saved) {
    try {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed) && parsed.length > 0 && parsed[0].cells) {
        excelSheets = parsed;
      }
    } catch (e) {}
  }

  if (!excelSheets || excelSheets.length === 0) {
    loadExcelSample('budget', true);
  } else {
    renderExcelWorkspace();
  }

  const formulaInput = document.getElementById('excelFormulaInput');
  formulaInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      hideFormulaAutocomplete();
      confirmFormulaBarEdit();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      hideFormulaAutocomplete();
      cancelFormulaBarEdit();
    }
  });
  formulaInput.addEventListener('input', () => {
    setCellRawValue(selectedRow, selectedCol, formulaInput.value, false);
    updateFormulaAutocomplete(formulaInput.value);
  });
  formulaInput.addEventListener('blur', () => {
    setTimeout(hideFormulaAutocomplete, 180);
  });
}

function confirmFormulaBarEdit() {
  const formulaInput = document.getElementById('excelFormulaInput');
  setCellRawValue(selectedRow, selectedCol, formulaInput.value, true);
  selectExcelCell(Math.min(getActiveSheet().rows - 1, selectedRow + 1), selectedCol);
}

function cancelFormulaBarEdit() {
  updateExcelFormulaBarAndStats();
  document.getElementById('excelFormulaInput').blur();
}

function getActiveSheet() {
  return excelSheets[activeSheetIdx] || excelSheets[0];
}

function saveExcelState() {
  try {
    localStorage.setItem(STORAGE_KEYS.EXCEL_DATA, JSON.stringify(excelSheets));
  } catch (err) {
    console.warn('[NewtOffice] localStorage quota exceeded, keeping state in memory:', err);
  }
  markAutoSaved();
  window.dispatchEvent(new CustomEvent('newoffice:dirty', { detail: { mode: 'excel' } }));
}

function setCellRawValue(r, c, rawVal, fullRender = true, skipUndo = false) {
  if (!skipUndo && window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) {
    window.ExcelUndoManager.pushSnapshot();
  }
  const sheet = getActiveSheet();
  const key = `${r},${c}`;
  if (!sheet.cells[key]) {
    sheet.cells[key] = { raw: '', comma: true };
  }
  sheet.cells[key].raw = String(rawVal ?? '');
  delete sheet.cells[key].cachedVal;
  invalidateHyperFormulaCache();
  saveExcelState();
  if (fullRender) {
    renderExcelGrid();
    updateExcelFormulaBarAndStats();
  }
}

function getCellObj(sheet, r, c) {
  return sheet.cells[`${r},${c}`] || null;
}

/* ============================================================================
 * FULL 400+ EXCEL FORMULA ENGINE (HyperFormula + Native Built-in Engine)
 * Supports: VLOOKUP, HLOOKUP, XLOOKUP, INDEX, MATCH, IF, IFS, IFERROR, SWITCH,
 * SUMIF, SUMIFS, COUNTIF, COUNTIFS, AVERAGEIF, COUNTA, ROUND, ROUNDUP, ROUNDDOWN,
 * LEFT, RIGHT, MID, LEN, TRIM, CONCAT, SUBSTITUTE, FIND, UPPER, LOWER, TEXT,
 * TODAY, NOW, DATE, YEAR, MONTH, DAY, DATEDIF, EOMONTH, PMT, PV, FV, NPV, etc.
 * ============================================================================ */

let hfInstance = null;
let hfCacheDirty = true;

function invalidateHyperFormulaCache() {
  hfCacheDirty = true;
}

function onHyperFormulaLoaded() {
  invalidateHyperFormulaCache();
  const badge = document.getElementById('formulaEngineBadge');
  if (badge) {
    badge.textContent = '⚡ 400+ 오리지널 엑셀 함수 엔진(HyperFormula) 활성';
  }
  if (currentMode === 'excel' && getActiveSheet()) {
    renderExcelGrid();
    updateExcelFormulaBarAndStats();
  }
}

function rebuildHyperFormulaIfNeeded() {
  if (typeof HyperFormula === 'undefined') return null;
  if (!hfCacheDirty && hfInstance) return hfInstance;

  try {
    const sheetsObj = {};
    excelSheets.forEach((sh) => {
      let maxR = Math.min(sh.rows, 60);
      let maxC = Math.min(sh.cols, 26);
      Object.keys(sh.cells).forEach((k) => {
        const [r, c] = k.split(',').map(Number);
        if (r + 1 > maxR) maxR = r + 1;
        if (c + 1 > maxC) maxC = c + 1;
      });

      const matrix = [];
      for (let r = 0; r < maxR; r++) {
        const rowArr = [];
        for (let c = 0; c < maxC; c++) {
          const cell = sh.cells[`${r},${c}`];
          if (!cell || cell.raw === '' || cell.raw === null || cell.raw === undefined) {
            rowArr.push(null);
          } else {
            const rawStr = String(cell.raw).trim();
            if (rawStr.startsWith('=')) {
              rowArr.push(rawStr);
            } else {
              const cleaned = rawStr.replace(/,/g, '');
              const num = Number(cleaned);
              if (cleaned !== '' && !isNaN(num) && /^-?\d+(\.\d+)?$/.test(cleaned)) {
                rowArr.push(num);
              } else {
                rowArr.push(rawStr);
              }
            }
          }
        }
        matrix.push(rowArr);
      }
      sheetsObj[sh.name] = matrix;
    });

    hfInstance = HyperFormula.buildFromSheets(sheetsObj, {
      licenseKey: 'gpl-v3'
    });
    hfCacheDirty = false;
    return hfInstance;
  } catch (e) {
    console.warn('HyperFormula build fallback:', e);
    return null;
  }
}

// Helper: Split top-level arguments by comma respecting quotes & nested parentheses
function splitFormulaArgs(argString) {
  const args = [];
  let current = '';
  let depth = 0;
  let inQuotes = false;

  for (let i = 0; i < argString.length; i++) {
    const ch = argString[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
      current += ch;
    } else if (!inQuotes && ch === '(') {
      depth++;
      current += ch;
    } else if (!inQuotes && ch === ')') {
      depth--;
      current += ch;
    } else if (!inQuotes && depth === 0 && ch === ',') {
      args.push(current.trim());
      current = '';
    } else {
      current += ch;
    }
  }
  if (current.trim() !== '' || argString.endsWith(',')) {
    args.push(current.trim());
  }
  return args;
}

function getRangeMatrixValues(sheet, rangeStr, visited) {
  const clean = rangeStr.replace(/\$/g, '').trim();
  const parts = clean.split(':');
  if (parts.length !== 2) return [];
  const s = addrToCellCoord(parts[0]);
  const e = addrToCellCoord(parts[1]);
  if (!s || !e) return [];
  const r1 = Math.min(s.r, e.r);
  const r2 = Math.max(s.r, e.r);
  const c1 = Math.min(s.c, e.c);
  const c2 = Math.max(s.c, e.c);

  const matrix = [];
  for (let r = r1; r <= r2; r++) {
    const row = [];
    for (let c = c1; c <= c2; c++) {
      row.push(evaluateCellValue(sheet, r, c, new Set(visited)));
    }
    matrix.push(row);
  }
  return matrix;
}

function flattenMatrix(mat) {
  const out = [];
  mat.forEach((row) => row.forEach((v) => out.push(v)));
  return out;
}

function matchesExcelCriterion(cellVal, criterionRaw) {
  const crit = String(criterionRaw).replace(/^"|"$/g, '').trim();
  const m = crit.match(/^(>=|<=|<>|>|<|=)(.*)$/);
  if (m) {
    const op = m[1];
    const rhsRaw = m[2].trim();
    const lhsNum = Number(cellVal);
    const rhsNum = Number(rhsRaw);
    const bothNum = cellVal !== '' && rhsRaw !== '' && !isNaN(lhsNum) && !isNaN(rhsNum);
    const a = bothNum ? lhsNum : String(cellVal);
    const b = bothNum ? rhsNum : rhsRaw;
    if (op === '>') return a > b;
    if (op === '>=') return a >= b;
    if (op === '<') return a < b;
    if (op === '<=') return a <= b;
    if (op === '<>') return a !== b;
    if (op === '=') return a === b;
  }
  const n1 = Number(cellVal);
  const n2 = Number(crit);
  if (cellVal !== '' && crit !== '' && !isNaN(n1) && !isNaN(n2)) {
    return n1 === n2;
  }
  return String(cellVal).toLowerCase() === crit.toLowerCase();
}

function evalSingleFormulaNode(sheet, exprStr, visited) {
  const s = String(exprStr).trim();
  if (s === '') return '';

  // Quoted string literal
  if (s.startsWith('"') && s.endsWith('"') && s.length >= 2) {
    return s.slice(1, -1);
  }
  // Boolean literals
  if (s.toUpperCase() === 'TRUE') return true;
  if (s.toUpperCase() === 'FALSE') return false;

  // Number literal
  if (/^-?\d+(\.\d+)?$/.test(s)) {
    return Number(s);
  }

  // Direct Cell Reference (e.g. A1, $C$2)
  const cleanCell = s.replace(/\$/g, '');
  if (/^[A-Za-z]{1,2}\d{1,3}$/.test(cleanCell)) {
    const coord = addrToCellCoord(cleanCell);
    if (coord) return evaluateCellValue(sheet, coord.r, coord.c, new Set(visited));
  }

  // Function call: FNNAME(...)
  const fnMatch = s.match(/^([A-Za-z0-9_]+)\s*\(([\s\S]*)\)$/);
  if (fnMatch) {
    const fn = fnMatch[1].toUpperCase();
    const argsRaw = splitFormulaArgs(fnMatch[2]);

    const evalArg = (idx) => (idx < argsRaw.length ? evalSingleFormulaNode(sheet, argsRaw[idx], visited) : '');
    const getFlatValues = (rawArg) => {
      if (rawArg.includes(':')) {
        return flattenMatrix(getRangeMatrixValues(sheet, rawArg, visited));
      }
      return [evalSingleFormulaNode(sheet, rawArg, visited)];
    };
    const getNumsFromArgs = () => {
      const nums = [];
      argsRaw.forEach((arg) => {
        getFlatValues(arg).forEach((v) => {
          const n = Number(v);
          if (v !== '' && v !== null && v !== false && v !== true && !isNaN(n)) nums.push(n);
        });
      });
      return nums;
    };

    if (fn === 'SUM') return getNumsFromArgs().reduce((a, b) => a + b, 0);
    if (fn === 'AVERAGE' || fn === 'AVG') {
      const nums = getNumsFromArgs();
      return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
    }
    if (fn === 'MIN') {
      const nums = getNumsFromArgs();
      return nums.length ? Math.min(...nums) : 0;
    }
    if (fn === 'MAX') {
      const nums = getNumsFromArgs();
      return nums.length ? Math.max(...nums) : 0;
    }
    if (fn === 'COUNT') return getNumsFromArgs().length;
    if (fn === 'COUNTA') {
      let cnt = 0;
      argsRaw.forEach((arg) => {
        getFlatValues(arg).forEach((v) => {
          if (v !== '' && v !== null && v !== undefined) cnt++;
        });
      });
      return cnt;
    }
    if (fn === 'COUNTBLANK') {
      let cnt = 0;
      argsRaw.forEach((arg) => {
        getFlatValues(arg).forEach((v) => {
          if (v === '' || v === null || v === undefined) cnt++;
        });
      });
      return cnt;
    }
    if (fn === 'MEDIAN') {
      const nums = getNumsFromArgs().sort((a, b) => a - b);
      if (!nums.length) return 0;
      const mid = Math.floor(nums.length / 2);
      return nums.length % 2 !== 0 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
    }
    if (fn === 'PRODUCT') {
      const nums = getNumsFromArgs();
      return nums.length ? nums.reduce((a, b) => a * b, 1) : 0;
    }
    if (fn === 'ROUND') {
      const n = Number(evalArg(0)) || 0;
      const d = Number(evalArg(1)) || 0;
      const f = Math.pow(10, d);
      return Math.round(n * f) / f;
    }
    if (fn === 'ROUNDUP') {
      const n = Number(evalArg(0)) || 0;
      const d = Number(evalArg(1)) || 0;
      const f = Math.pow(10, d);
      return (n >= 0 ? Math.ceil(n * f) : Math.floor(n * f)) / f;
    }
    if (fn === 'ROUNDDOWN' || fn === 'TRUNC') {
      const n = Number(evalArg(0)) || 0;
      const d = Number(evalArg(1)) || 0;
      const f = Math.pow(10, d);
      return Math.trunc(n * f) / f;
    }
    if (fn === 'INT') return Math.floor(Number(evalArg(0)) || 0);
    if (fn === 'ABS') return Math.abs(Number(evalArg(0)) || 0);
    if (fn === 'SQRT') return Math.sqrt(Number(evalArg(0)) || 0);
    if (fn === 'POWER') return Math.pow(Number(evalArg(0)) || 0, Number(evalArg(1)) || 0);
    if (fn === 'MOD') return (Number(evalArg(0)) || 0) % (Number(evalArg(1)) || 1);

    // Logical: IF, IFS, IFERROR, AND, OR, NOT
    if (fn === 'IF') {
      const cond = Boolean(evalArg(0));
      return cond ? evalArg(1) : (argsRaw.length > 2 ? evalArg(2) : false);
    }
    if (fn === 'IFS') {
      for (let i = 0; i < argsRaw.length - 1; i += 2) {
        if (Boolean(evalArg(i))) return evalArg(i + 1);
      }
      return '#N/A';
    }
    if (fn === 'IFERROR') {
      const v = evalArg(0);
      return String(v).startsWith('#') ? evalArg(1) : v;
    }
    if (fn === 'AND') return argsRaw.every((_, i) => Boolean(evalArg(i)));
    if (fn === 'OR') return argsRaw.some((_, i) => Boolean(evalArg(i)));
    if (fn === 'NOT') return !Boolean(evalArg(0));

    // Conditional Aggregation: SUMIF, COUNTIF, AVERAGEIF
    if (fn === 'COUNTIF') {
      const rangeVals = getFlatValues(argsRaw[0] || '');
      const crit = evalArg(1);
      return rangeVals.filter((v) => matchesExcelCriterion(v, crit)).length;
    }
    if (fn === 'SUMIF') {
      const rangeVals = getFlatValues(argsRaw[0] || '');
      const crit = evalArg(1);
      const sumVals = argsRaw.length > 2 ? getFlatValues(argsRaw[2]) : rangeVals;
      let total = 0;
      rangeVals.forEach((v, idx) => {
        if (matchesExcelCriterion(v, crit)) {
          const n = Number(sumVals[idx]);
          if (!isNaN(n)) total += n;
        }
      });
      return total;
    }
    if (fn === 'AVERAGEIF') {
      const rangeVals = getFlatValues(argsRaw[0] || '');
      const crit = evalArg(1);
      const avgVals = argsRaw.length > 2 ? getFlatValues(argsRaw[2]) : rangeVals;
      let total = 0;
      let cnt = 0;
      rangeVals.forEach((v, idx) => {
        if (matchesExcelCriterion(v, crit)) {
          const n = Number(avgVals[idx]);
          if (!isNaN(n)) {
            total += n;
            cnt++;
          }
        }
      });
      return cnt ? total / cnt : 0;
    }

    // Lookup: VLOOKUP, HLOOKUP, XLOOKUP, INDEX, MATCH
    if (fn === 'VLOOKUP') {
      const lookupVal = evalArg(0);
      const mat = getRangeMatrixValues(sheet, argsRaw[1] || '', visited);
      const colIdx = (Number(evalArg(2)) || 1) - 1;
      for (let r = 0; r < mat.length; r++) {
        if (String(mat[r][0]).toLowerCase() === String(lookupVal).toLowerCase()) {
          return mat[r][colIdx] !== undefined ? mat[r][colIdx] : '#REF!';
        }
      }
      return '#N/A';
    }
    if (fn === 'HLOOKUP') {
      const lookupVal = evalArg(0);
      const mat = getRangeMatrixValues(sheet, argsRaw[1] || '', visited);
      const rowIdx = (Number(evalArg(2)) || 1) - 1;
      if (mat.length === 0) return '#N/A';
      for (let c = 0; c < mat[0].length; c++) {
        if (String(mat[0][c]).toLowerCase() === String(lookupVal).toLowerCase()) {
          return mat[rowIdx]?.[c] !== undefined ? mat[rowIdx][c] : '#REF!';
        }
      }
      return '#N/A';
    }
    if (fn === 'XLOOKUP') {
      const lookupVal = evalArg(0);
      const lookArr = getFlatValues(argsRaw[1] || '');
      const retArr = getFlatValues(argsRaw[2] || '');
      const notFound = argsRaw.length > 3 ? evalArg(3) : '#N/A';
      for (let i = 0; i < lookArr.length; i++) {
        if (String(lookArr[i]).toLowerCase() === String(lookupVal).toLowerCase()) {
          return retArr[i] !== undefined ? retArr[i] : notFound;
        }
      }
      return notFound;
    }
    if (fn === 'MATCH') {
      const lookupVal = evalArg(0);
      const lookArr = getFlatValues(argsRaw[1] || '');
      for (let i = 0; i < lookArr.length; i++) {
        if (String(lookArr[i]).toLowerCase() === String(lookupVal).toLowerCase()) {
          return i + 1;
        }
      }
      return '#N/A';
    }
    if (fn === 'INDEX') {
      const mat = getRangeMatrixValues(sheet, argsRaw[0] || '', visited);
      const rIdx = (Number(evalArg(1)) || 1) - 1;
      const cIdx = argsRaw.length > 2 ? (Number(evalArg(2)) || 1) - 1 : 0;
      return mat[rIdx]?.[cIdx] !== undefined ? mat[rIdx][cIdx] : '#REF!';
    }

    // Text functions: LEFT, RIGHT, MID, LEN, TRIM, UPPER, LOWER, CONCAT, CONCATENATE, SUBSTITUTE
    if (fn === 'LEFT') {
      const str = String(evalArg(0));
      const n = argsRaw.length > 1 ? Number(evalArg(1)) : 1;
      return str.slice(0, n);
    }
    if (fn === 'RIGHT') {
      const str = String(evalArg(0));
      const n = argsRaw.length > 1 ? Number(evalArg(1)) : 1;
      return str.slice(Math.max(0, str.length - n));
    }
    if (fn === 'MID') {
      const str = String(evalArg(0));
      const start = Math.max(1, Number(evalArg(1)) || 1) - 1;
      const len = Number(evalArg(2)) || 0;
      return str.slice(start, start + len);
    }
    if (fn === 'LEN') return String(evalArg(0)).length;
    if (fn === 'TRIM') return String(evalArg(0)).trim().replace(/\s+/g, ' ');
    if (fn === 'UPPER') return String(evalArg(0)).toUpperCase();
    if (fn === 'LOWER') return String(evalArg(0)).toLowerCase();
    if (fn === 'CONCAT' || fn === 'CONCATENATE') {
      return argsRaw.map((_, i) => String(evalArg(i))).join('');
    }
    if (fn === 'SUBSTITUTE') {
      const str = String(evalArg(0));
      const oldTxt = String(evalArg(1));
      const newTxt = String(evalArg(2));
      return str.split(oldTxt).join(newTxt);
    }
    if (fn === 'VALUE') return Number(String(evalArg(0)).replace(/,/g, '')) || 0;

    // Date & Financial: TODAY, NOW, YEAR, MONTH, DAY, PMT
    if (fn === 'TODAY') return new Date().toISOString().slice(0, 10);
    if (fn === 'NOW') return new Date().toISOString().slice(0, 16).replace('T', ' ');
    if (fn === 'YEAR') return new Date(String(evalArg(0))).getFullYear() || new Date().getFullYear();
    if (fn === 'MONTH') return (new Date(String(evalArg(0))).getMonth() + 1) || (new Date().getMonth() + 1);
    if (fn === 'DAY') return new Date(String(evalArg(0))).getDate() || new Date().getDate();
    if (fn === 'PMT') {
      const rate = Number(evalArg(0)) || 0;
      const nper = Number(evalArg(1)) || 1;
      const pv = Number(evalArg(2)) || 0;
      if (rate === 0) return -(pv / nper);
      return Math.round((-(pv * rate) / (1 - Math.pow(1 + rate, -nper))) * 100) / 100;
    }
  }

  // Comparison expressions (e.g. D2>C2, A2="고정지출")
  const cmpMatch = s.match(/^([^><=]+)(>=|<=|<>|>|<|=)([^><=]+)$/);
  if (cmpMatch) {
    const lhs = evalSingleFormulaNode(sheet, cmpMatch[1], visited);
    const op = cmpMatch[2];
    const rhs = evalSingleFormulaNode(sheet, cmpMatch[3], visited);
    const n1 = Number(lhs);
    const n2 = Number(rhs);
    const bothNum = lhs !== '' && rhs !== '' && !isNaN(n1) && !isNaN(n2);
    const a = bothNum ? n1 : String(lhs);
    const b = bothNum ? n2 : String(rhs);
    if (op === '>') return a > b;
    if (op === '>=') return a >= b;
    if (op === '<') return a < b;
    if (op === '<=') return a <= b;
    if (op === '<>') return a !== b;
    if (op === '=') return a === b;
  }

  return null;
}

function fallbackToCachedIfErr(cell, res) {
  if (cell && cell.cachedVal !== undefined && cell.cachedVal !== '') {
    if (res === '' || res === null || res === undefined) return cell.cachedVal;
    if (typeof res === 'string' && /^#(NAME|VALUE|REF|NUM|N\/A|ERROR|DIV\/0)/i.test(res.trim())) {
      return cell.cachedVal;
    }
  }
  return res;
}

function evaluateCellValue(sheet, r, c, visited = new Set()) {
  const key = `${r},${c}`;
  if (visited.has(key)) return '#REF!';
  visited.add(key);

  const cell = sheet.cells[key];
  if (!cell || cell.raw === '' || cell.raw === null || cell.raw === undefined) {
    return '';
  }

  const rawStr = String(cell.raw).trim();
  if (!rawStr.startsWith('=')) {
    const cleaned = rawStr.replace(/,/g, '');
    const num = Number(cleaned);
    if (cleaned !== '' && !isNaN(num) && /^-?\d+(\.\d+)?$/.test(cleaned)) {
      return num;
    }
    return rawStr;
  }

  const exprBody = rawStr.slice(1).trim();

  // 1. Try Native Built-in Rich Evaluator First
  try {
    const directRes = evalSingleFormulaNode(sheet, exprBody, visited);
    if (directRes !== null && directRes !== undefined) {
      if (typeof directRes === 'number' && isFinite(directRes)) {
        return Math.round(directRes * 100) / 100;
      }
      const checked = fallbackToCachedIfErr(cell, directRes);
      if (checked !== directRes) return checked;
      return directRes;
    }
  } catch (e) {}

  // 2. Try HyperFormula (400+ Full Original Excel Functions) if loaded
  if (typeof HyperFormula !== 'undefined') {
    const hf = rebuildHyperFormulaIfNeeded();
    if (hf) {
      try {
        const sheetId = hf.getSheetId(sheet.name);
        if (sheetId !== undefined) {
          const hfVal = hf.getCellValue({ sheet: sheetId, col: c, row: r });
          if (hfVal !== null && hfVal !== undefined) {
            if (typeof hfVal === 'object' && hfVal.value) {
              return fallbackToCachedIfErr(cell, hfVal.value);
            }
            if (typeof hfVal === 'number' && isFinite(hfVal)) {
              return Math.round(hfVal * 100) / 100;
            }
            return fallbackToCachedIfErr(cell, hfVal);
          }
        }
      } catch (e) {}
    }
  }

  // 3. Fallback arithmetic with inline cell & function substitution
  try {
    let expr = exprBody;

    expr = expr.replace(/\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(\s*([A-Za-z]+\d+)\s*:\s*([A-Za-z]+\d+)\s*\)/gi, (_, fn, startAddr, endAddr) => {
      return String(evalSingleFormulaNode(sheet, `${fn}(${startAddr}:${endAddr})`, visited) || 0);
    });

    expr = expr.replace(/\$?([A-Za-z]{1,2})\$?(\d{1,3})\b/g, (_, colL, rowN) => {
      const coord = addrToCellCoord(`${colL}${rowN}`);
      if (!coord) return '0';
      const val = evaluateCellValue(sheet, coord.r, coord.c, new Set(visited));
      const n = Number(val);
      return val !== '' && !isNaN(n) ? String(n) : '0';
    });

    if (!/^[0-9+\-*/().\s]+$/.test(expr)) {
      return fallbackToCachedIfErr(cell, '#VALUE!');
    }
    const result = Function(`"use strict"; return (${expr});`)();
    if (typeof result === 'number' && isFinite(result)) {
      return Math.round(result * 100) / 100;
    }
    return fallbackToCachedIfErr(cell, result);
  } catch (err) {
    return fallbackToCachedIfErr(cell, '#ERROR');
  }
}

/* ==================== EXCEL FUNCTION CATALOG & WIZARD MODAL ==================== */
const EXCEL_FUNCTION_CATALOG = [
  // 수학/삼각 (MATH)
  { name: 'SUM', cat: 'MATH', syntax: '=SUM(C2:C7)', desc: '지정한 범위의 모든 숫자를 더합니다.' },
  { name: 'SUMIF', cat: 'MATH', syntax: '=SUMIF(A2:A7, "고정지출", D2:D7)', desc: '주어진 조건에 맞는 셀들의 합계를 구합니다.' },
  { name: 'SUMIFS', cat: 'MATH', syntax: '=SUMIFS(D2:D7, A2:A7, "고정지출", C2:C7, ">10000")', desc: '여러 조건에 모두 맞는 셀들의 합계를 구합니다.' },
  { name: 'SUMPRODUCT', cat: 'MATH', syntax: '=SUMPRODUCT(C2:C5, D2:D5)', desc: '배열 또는 범위의 대응하는 값끼리 곱한 뒤 그 합계를 구합니다.' },
  { name: 'ROUND', cat: 'MATH', syntax: '=ROUND(E2, 0)', desc: '숫자를 지정한 자릿수로 반올림합니다.' },
  { name: 'ROUNDUP', cat: 'MATH', syntax: '=ROUNDUP(E2, 0)', desc: '숫자를 지정한 자릿수로 무조건 올림합니다.' },
  { name: 'ROUNDDOWN', cat: 'MATH', syntax: '=ROUNDDOWN(E2, 0)', desc: '숫자를 지정한 자릿수로 무조건 내림(버림)합니다.' },
  { name: 'SUBTOTAL', cat: 'MATH', syntax: '=SUBTOTAL(9, C2:C7)', desc: '목록이나 데이터베이스의 부분합(9=합계, 1=평균)을 구합니다.' },
  { name: 'ABS', cat: 'MATH', syntax: '=ABS(E2)', desc: '숫자의 부호를 제외한 절댓값을 반환합니다.' },
  { name: 'INT', cat: 'MATH', syntax: '=INT(E2)', desc: '숫자를 가장 가까운 정수로 내림합니다.' },
  { name: 'MOD', cat: 'MATH', syntax: '=MOD(C2, 10)', desc: '나눗셈의 나머지를 반환합니다.' },
  { name: 'POWER', cat: 'MATH', syntax: '=POWER(1.12, 5)', desc: '거듭제곱 값을 계산합니다.' },
  { name: 'SQRT', cat: 'MATH', syntax: '=SQRT(C2)', desc: '양의 제곱근을 구합니다.' },
  { name: 'PRODUCT', cat: 'MATH', syntax: '=PRODUCT(C2:D2)', desc: '인수로 지정한 숫자를 모두 곱합니다.' },

  // 통계 (STAT)
  { name: 'AVERAGE', cat: 'STAT', syntax: '=AVERAGE(C2:C7)', desc: '지정한 범위의 산술 평균을 구합니다.' },
  { name: 'AVERAGEIF', cat: 'STAT', syntax: '=AVERAGEIF(A2:A7, "고정지출", D2:D7)', desc: '조건에 맞는 셀들의 평균을 구합니다.' },
  { name: 'COUNT', cat: 'STAT', syntax: '=COUNT(C2:C7)', desc: '범위 내에서 숫자가 포함된 셀의 개수를 셉니다.' },
  { name: 'COUNTA', cat: 'STAT', syntax: '=COUNTA(A2:A7)', desc: '범위 내에서 비어 있지 않은 모든 셀의 개수를 셉니다.' },
  { name: 'COUNTBLANK', cat: 'STAT', syntax: '=COUNTBLANK(A2:A10)', desc: '범위 내에서 비어 있는 셀의 개수를 셉니다.' },
  { name: 'COUNTIF', cat: 'STAT', syntax: '=COUNTIF(A2:A7, "고정지출")', desc: '지정한 조건에 맞는 셀의 개수를 구합니다.' },
  { name: 'COUNTIFS', cat: 'STAT', syntax: '=COUNTIFS(A2:A7, "고정지출", D2:D7, ">50000")', desc: '여러 조건을 충족하는 셀의 개수를 구합니다.' },
  { name: 'MAX', cat: 'STAT', syntax: '=MAX(C2:C7)', desc: '범위 내에서 가장 큰 최댓값을 반환합니다.' },
  { name: 'MIN', cat: 'STAT', syntax: '=MIN(C2:C7)', desc: '범위 내에서 가장 작은 최솟값을 반환합니다.' },
  { name: 'MEDIAN', cat: 'STAT', syntax: '=MEDIAN(C2:C7)', desc: '주어진 숫자 집합의 중앙값을 반환합니다.' },
  { name: 'LARGE', cat: 'STAT', syntax: '=LARGE(C2:C7, 2)', desc: '데이터 집합에서 k번째로 큰 값을 반환합니다.' },
  { name: 'SMALL', cat: 'STAT', syntax: '=SMALL(C2:C7, 2)', desc: '데이터 집합에서 k번째로 작은 값을 반환합니다.' },
  { name: 'STDEV.S', cat: 'STAT', syntax: '=STDEV.S(C2:C7)', desc: '표본 집단의 표준 편차를 구합니다.' },

  // 논리 (LOGIC)
  { name: 'IF', cat: 'LOGIC', syntax: '=IF(D2>C2, "예산초과", "정상")', desc: '조건이 참일 때와 거짓일 때 각각 다른 값을 반환합니다.' },
  { name: 'IFS', cat: 'LOGIC', syntax: '=IFS(D2>500000, "고액", D2>100000, "중간", TRUE, "소액")', desc: '여러 조건을 순차적으로 검사하여 첫 번째 참인 결과를 반환합니다.' },
  { name: 'IFERROR', cat: 'LOGIC', syntax: '=IFERROR(C2/D2, 0)', desc: '수식에서 오류(#DIV/0!, #N/A 등)가 발생하면 지정한 대체 값을 반환합니다.' },
  { name: 'AND', cat: 'LOGIC', syntax: '=AND(C2>0, D2>0)', desc: '모든 인수가 참(TRUE)이면 TRUE를 반환합니다.' },
  { name: 'OR', cat: 'LOGIC', syntax: '=OR(C2>500000, D2>500000)', desc: '인수 중 하나라도 참이면 TRUE를 반환합니다.' },
  { name: 'NOT', cat: 'LOGIC', syntax: '=NOT(C2=0)', desc: '논리값의 반대(TRUE↔FALSE)를 반환합니다.' },
  { name: 'SWITCH', cat: 'LOGIC', syntax: '=SWITCH(A2, "고정지출", "필수", "저축/투자", "자산", "기타")', desc: '값 목록과 식을 비교하여 일치하는 첫 번째 결과를 반환합니다.' },

  // 찾기/참조 (LOOKUP)
  { name: 'VLOOKUP', cat: 'LOOKUP', syntax: '=VLOOKUP("식비 / 마트 장보기", B2:E7, 3, 0)', desc: '표의 첫 열에서 값을 찾아 같은 행의 지정한 열 값을 가져옵니다.' },
  { name: 'XLOOKUP', cat: 'LOOKUP', syntax: '=XLOOKUP("통신비 및 인터넷 요금", B2:B7, D2:D7, "없음")', desc: '범위에서 항목을 검색하여 일치하는 항목을 반환하는 최신 검색 함수입니다.' },
  { name: 'HLOOKUP', cat: 'LOOKUP', syntax: '=HLOOKUP("월 예산 (원)", A1:F7, 2, 0)', desc: '표의 첫 행에서 값을 찾아 같은 열의 지정한 행 값을 가져옵니다.' },
  { name: 'INDEX', cat: 'LOOKUP', syntax: '=INDEX(A2:F7, 2, 3)', desc: '테이블이나 범위에서 지정한 행과 열 위치의 값을 반환합니다.' },
  { name: 'MATCH', cat: 'LOOKUP', syntax: '=MATCH("고정지출", A2:A7, 0)', desc: '범위에서 지정한 항목의 상대 위치(순번)를 찾습니다.' },
  { name: 'CHOOSE', cat: 'LOOKUP', syntax: '=CHOOSE(2, "1등급", "2등급", "3등급")', desc: '인덱스 번호를 사용하여 값 목록에서 값을 선택합니다.' },

  // 텍스트 (TEXT)
  { name: 'LEFT', cat: 'TEXT', syntax: '=LEFT(A2, 2)', desc: '텍스트 문자열의 시작(왼쪽)부터 지정한 수만큼 문자를 추출합니다.' },
  { name: 'RIGHT', cat: 'TEXT', syntax: '=RIGHT(A2, 2)', desc: '텍스트 문자열의 끝(오른쪽)부터 지정한 수만큼 문자를 추출합니다.' },
  { name: 'MID', cat: 'TEXT', syntax: '=MID(B2, 1, 4)', desc: '문자열의 지정한 시작 위치부터 원하는 개수만큼 문자를 추출합니다.' },
  { name: 'LEN', cat: 'TEXT', syntax: '=LEN(B2)', desc: '텍스트 문자열의 글자 수를 반환합니다.' },
  { name: 'CONCAT', cat: 'TEXT', syntax: '=CONCAT(A2, " - ", B2)', desc: '여러 텍스트 항목을 하나의 문자열로 결합합니다.' },
  { name: 'SUBSTITUTE', cat: 'TEXT', syntax: '=SUBSTITUTE(B2, "요금", "비용")', desc: '텍스트 문자열에서 기존 텍스트를 새 텍스트로 바꿉니다.' },
  { name: 'TRIM', cat: 'TEXT', syntax: '=TRIM(B2)', desc: '텍스트의 앞뒤 공백 및 중복 공백을 제거합니다.' },
  { name: 'UPPER', cat: 'TEXT', syntax: '=UPPER("newt office")', desc: '영문 텍스트를 모두 대문자로 변환합니다.' },
  { name: 'LOWER', cat: 'TEXT', syntax: '=LOWER("NEWT OFFICE")', desc: '영문 텍스트를 모두 소문자로 변환합니다.' },
  { name: 'VALUE', cat: 'TEXT', syntax: '=VALUE("125000")', desc: '숫자 형식의 텍스트를 실제 숫자로 변환합니다.' },

  // 날짜/시간 (DATE)
  { name: 'TODAY', cat: 'DATE', syntax: '=TODAY()', desc: '오늘 날짜(YYYY-MM-DD)를 반환합니다.' },
  { name: 'NOW', cat: 'DATE', syntax: '=NOW()', desc: '현재 날짜와 시간을 반환합니다.' },
  { name: 'YEAR', cat: 'DATE', syntax: '=YEAR(TODAY())', desc: '날짜에서 연도(Year)를 추출합니다.' },
  { name: 'MONTH', cat: 'DATE', syntax: '=MONTH(TODAY())', desc: '날짜에서 월(1~12)을 추출합니다.' },
  { name: 'DAY', cat: 'DATE', syntax: '=DAY(TODAY())', desc: '날짜에서 일(1~31)을 추출합니다.' },
  { name: 'DATE', cat: 'DATE', syntax: '=DATE(2026, 12, 31)', desc: '연, 월, 일을 조합하여 날짜를 생성합니다.' },
  { name: 'DATEDIF', cat: 'DATE', syntax: '=DATEDIF("2026-01-01", "2026-12-31", "D")', desc: '두 날짜 사이의 일수("D"), 개월수("M"), 연수("Y")를 계산합니다.' },
  { name: 'EOMONTH', cat: 'DATE', syntax: '=EOMONTH("2026-11-01", 0)', desc: '지정한 달의 마지막 날짜(말일)를 구합니다.' },
  { name: 'NETWORKDAYS', cat: 'DATE', syntax: '=NETWORKDAYS("2026-11-01", "2026-11-30")', desc: '두 날짜 사이의 주말을 제외한 실제 근무일수를 계산합니다.' },

  // 재무 (FINANCE)
  { name: 'PMT', cat: 'FINANCE', syntax: '=PMT(0.05/12, 36, 30000000)', desc: '고정 이자율과 정기 상환 방식에 따른 대출 월 상환금을 계산합니다.' },
  { name: 'PV', cat: 'FINANCE', syntax: '=PV(0.05/12, 36, -900000)', desc: '투자 또는 대출의 현재 가치(Present Value)를 구합니다.' },
  { name: 'FV', cat: 'FINANCE', syntax: '=FV(0.06/12, 60, -1000000)', desc: '정기 적금/투자의 미래 가치(Future Value)를 계산합니다.' },
  { name: 'NPV', cat: 'FINANCE', syntax: '=NPV(0.08, C2:C6)', desc: '할인율과 미래 현금 흐름을 사용해 순현재가치를 계산합니다.' },

  // 정보 (INFO)
  { name: 'ISBLANK', cat: 'INFO', syntax: '=ISBLANK(F2)', desc: '셀이 비어 있으면 TRUE를 반환합니다.' },
  { name: 'ISNUMBER', cat: 'INFO', syntax: '=ISNUMBER(C2)', desc: '값이 숫자이면 TRUE를 반환합니다.' },
  { name: 'ISTEXT', cat: 'INFO', syntax: '=ISTEXT(A2)', desc: '값이 텍스트이면 TRUE를 반환합니다.' },
  { name: 'ISERROR', cat: 'INFO', syntax: '=ISERROR(C2/0)', desc: '값이 오류 값이면 TRUE를 반환합니다.' }
];

function openFunctionWizardModal(category = 'ALL') {
  if (currentMode !== 'excel') switchOfficeMode('excel');
  const modal = document.getElementById('functionWizardModal');
  const catSelect = document.getElementById('fxCategorySelect');
  const searchInput = document.getElementById('fxSearchInput');
  if (catSelect) catSelect.value = category;
  if (searchInput) searchInput.value = '';
  modal.classList.remove('hidden');
  renderFunctionWizardList();
  setTimeout(() => searchInput?.focus(), 60);
}

function closeFunctionWizardModal() {
  document.getElementById('functionWizardModal').classList.add('hidden');
}

function renderFunctionWizardList() {
  const listEl = document.getElementById('fxWizardList');
  const q = (document.getElementById('fxSearchInput')?.value || '').trim().toLowerCase();
  const cat = document.getElementById('fxCategorySelect')?.value || 'ALL';

  const catLabels = {
    MATH: '수학/삼각',
    STAT: '통계',
    LOGIC: '논리',
    LOOKUP: '찾기/참조',
    TEXT: '텍스트',
    DATE: '날짜/시간',
    FINANCE: '재무',
    INFO: '정보'
  };

  const filtered = EXCEL_FUNCTION_CATALOG.filter((item) => {
    if (cat !== 'ALL' && item.cat !== cat) return false;
    if (!q) return true;
    return (
      item.name.toLowerCase().includes(q) ||
      item.desc.toLowerCase().includes(q) ||
      item.syntax.toLowerCase().includes(q)
    );
  });

  if (filtered.length === 0) {
    listEl.innerHTML = `<p style="padding:20px;color:#605e5c;font-size:13px;">검색어와 일치하는 기본 카탈로그 함수가 없습니다. 수식 입력줄에 <strong>=${escapeHtml(q.toUpperCase())}(...)</strong> 형태로 직접 입력하시면 400+ HyperFormula 엔진이 자동 계산합니다.</p>`;
    return;
  }

  listEl.innerHTML = filtered
    .map(
      (item) => `
      <div class="fx-card" onclick="applyWizardFunction('${item.syntax.replace(/'/g, "\\'").replace(/"/g, '&quot;')}')">
        <div class="fx-card-left">
          <div class="fx-card-syntax">${escapeHtml(item.syntax)}</div>
          <div class="fx-card-desc"><strong>${escapeHtml(item.name)}</strong> — ${escapeHtml(item.desc)}</div>
        </div>
        <span class="fx-card-cat">${catLabels[item.cat] || item.cat}</span>
      </div>
    `
    )
    .join('');
}

function applyWizardFunction(syntaxExample) {
  closeFunctionWizardModal();
  setCellRawValue(selectedRow, selectedCol, syntaxExample, true);
  const formulaInput = document.getElementById('excelFormulaInput');
  if (formulaInput) {
    formulaInput.value = syntaxExample;
    formulaInput.focus();
  }
  showToast(`${cellCoordToAddr(selectedRow, selectedCol)} 셀에 ${syntaxExample} 수식이 삽입되었습니다.`);
}

/* ---- Formula Bar Live Autocomplete Dropdown ---- */
function updateFormulaAutocomplete(val) {
  const popup = document.getElementById('formulaAutocompletePopup');
  if (!popup) return;
  const trimmed = String(val || '').trim();
  if (!trimmed.startsWith('=')) {
    popup.classList.add('hidden');
    return;
  }

  // Match last function token after '=' or '(' or ','
  const tokenMatch = trimmed.match(/[=,(+\-*/]\s*([A-Za-z]{1,12})$/);
  if (!tokenMatch) {
    popup.classList.add('hidden');
    return;
  }

  const prefix = tokenMatch[1].toUpperCase();
  const matches = EXCEL_FUNCTION_CATALOG.filter((f) => f.name.startsWith(prefix)).slice(0, 8);
  if (matches.length === 0) {
    popup.classList.add('hidden');
    return;
  }

  popup.innerHTML = matches
    .map(
      (f) => `
      <div class="ac-item" onmousedown="insertAutocompletedFunction('${f.name}', '${f.syntax.replace(/'/g, "\\'").replace(/"/g, '&quot;')}')">
        <strong>${f.name}</strong>
        <span>${escapeHtml(f.desc)}</span>
      </div>
    `
    )
    .join('');
  popup.classList.remove('hidden');
}

function hideFormulaAutocomplete() {
  const popup = document.getElementById('formulaAutocompletePopup');
  if (popup) popup.classList.add('hidden');
}

function insertAutocompletedFunction(fnName, sampleSyntax) {
  const formulaInput = document.getElementById('excelFormulaInput');
  const current = formulaInput.value.trim();
  if (/^=[A-Za-z]+$/.test(current)) {
    formulaInput.value = sampleSyntax;
  } else {
    formulaInput.value = current.replace(/([A-Za-z]+)$/, `${fnName}(`);
  }
  setCellRawValue(selectedRow, selectedCol, formulaInput.value, true);
  hideFormulaAutocomplete();
  setTimeout(() => formulaInput.focus(), 20);
}

function formatCellNumberOrText(cell, val) {
  if (excelShowFormulas && cell && typeof cell.raw === 'string' && cell.raw.startsWith('=')) {
    return cell.raw;
  }
  if (val === '' || val === null || val === undefined) return '';
  if (typeof val === 'number') {
    if (cell && typeof cell.decimals === 'number') {
      const d = Math.max(0, Math.min(6, cell.decimals));
      const formatted = val.toLocaleString('ko-KR', { minimumFractionDigits: d, maximumFractionDigits: d });
      if (cell.numFmt === 'currency') return '₩ ' + formatted;
      if (cell.numFmt === 'percent') return formatted + '%';
      return cell.comma === false ? val.toFixed(d) : formatted;
    }
    if (cell && (cell.numFmtCode || (typeof cell.numFmtId === 'number' && cell.numFmtId > 0)) && window.XlsxStyleEngine) {
      return window.XlsxStyleEngine.formatValueWithNumFmt(val, cell.numFmtCode, cell.numFmtId);
    }
    if (cell && cell.numFmt === 'currency') {
      return '₩ ' + val.toLocaleString('ko-KR');
    }
    if (cell && cell.numFmt === 'percent') {
      return val.toLocaleString('ko-KR') + '%';
    }
    if (cell && cell.comma === false) return String(val);
    return val.toLocaleString('ko-KR');
  }
  return String(val);
}

function formatDisplayValue(sheet, r, c) {
  const cell = getCellObj(sheet, r, c);
  const val = evaluateCellValue(sheet, r, c);
  return formatCellNumberOrText(cell, val);
}

function renderExcelWorkspace() {
  renderExcelSheetTabs();
  renderExcelGrid();
  updateExcelFormulaBarAndStats();
}

function renderExcelSheetTabs() {
  const container = document.getElementById('excelSheetTabs');
  if (!container) return;
  container.innerHTML = '';

  excelSheets.forEach((sh, idx) => {
    const btn = document.createElement('button');
    btn.className = `sheet-tab-btn ${idx === activeSheetIdx ? 'active' : ''}`;
    btn.textContent = sh.name;
    btn.onclick = () => {
      activeSheetIdx = idx;
      selectedRow = 0;
      selectedCol = 0;
      renderExcelWorkspace();
    };
    btn.ondblclick = () => {
      const newName = prompt('시트 이름 변경:', sh.name);
      if (newName && newName.trim()) {
        if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
        sh.name = newName.trim();
        invalidateHyperFormulaCache();
        saveExcelState();
        renderExcelSheetTabs();
      }
    };
    container.appendChild(btn);
  });
}

function cycleExcelSheet(delta) {
  const next = activeSheetIdx + delta;
  if (next < 0 || next >= excelSheets.length) return;
  activeSheetIdx = next;
  renderExcelWorkspace();
}

function addNewExcelSheet() {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const newName = `Sheet${excelSheets.length + 1}`;
  excelSheets.push(createBlankExcelSheet(newName, 40, 15));
  activeSheetIdx = excelSheets.length - 1;
  selectedRow = 0;
  selectedCol = 0;
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelWorkspace();
  showToast(`'${newName}' 시트가 추가되었습니다.`);
}

function estimateTextVisualWidth(str) {
  let w = 0;
  const s = String(str || '');
  for (let i = 0; i < s.length; i++) {
    const code = s.charCodeAt(i);
    if ((code >= 0x3131 && code <= 0xd79d) || (code >= 0x4e00 && code <= 0x9fff) || (code >= 0xff00 && code <= 0xffef)) {
      w += 1.65;
    } else if (code >= 65 && code <= 90) {
      w += 1.1;
    } else {
      w += 0.92;
    }
  }
  return w;
}

function renderExcelGrid() {
  const sheet = getActiveSheet();
  const table = document.getElementById('excelGridTable');
  if (!sheet || !table) return;

  table.classList.toggle('hide-gridlines', !showExcelGridlines);
  table.classList.toggle('hide-headers', !showExcelHeaders);
  table.classList.toggle('freeze-top-row', freezeExcelTopRow);

  // Per-render memoization avoids double-evaluating cells across width calculation and body rendering
  const evalCache = new Map();
  const dispCache = new Map();
  const getEval = (r, c) => {
    const k = `${r},${c}`;
    if (evalCache.has(k)) return evalCache.get(k);
    const v = evaluateCellValue(sheet, r, c);
    evalCache.set(k, v);
    return v;
  };
  const getDisp = (r, c) => {
    const k = `${r},${c}`;
    if (dispCache.has(k)) return dispCache.get(k);
    const cell = getCellObj(sheet, r, c);
    const val = getEval(r, c);
    const disp = formatCellNumberOrText(cell, val);
    dispCache.set(k, disp);
    return disp;
  };

  // Build merged cell maps (colspan / rowspan)
  const mergeMasterMap = new Map();
  const mergeCoveredSet = new Set();
  (sheet.merges || []).forEach((m) => {
    if (!m || m.r1 < 0 || m.c1 < 0) return;
    if (m.r2 === m.r1 && m.c2 === m.c1) return;
    const cs = m.c2 - m.c1 + 1;
    const rs = m.r2 - m.r1 + 1;
    mergeMasterMap.set(`${m.r1},${m.c1}`, { colspan: cs, rowspan: rs });
    for (let mr = m.r1; mr <= m.r2; mr++) {
      for (let mc = m.c1; mc <= m.c2; mc++) {
        if (mr === m.r1 && mc === m.c1) continue;
        mergeCoveredSet.add(`${mr},${mc}`);
      }
    }
  });

  // Honor explicit Excel column widths when present, else auto-fit from first 80 rows (skipping merged wide banners)
  const isMobile = typeof window !== 'undefined' && window.innerWidth <= 768;
  const minW = isMobile ? 82 : 96;
  const maxW = isMobile ? 260 : 420;
  const emptyW = isMobile ? 86 : 110;
  const scanRows = Math.min(sheet.rows, 80);
  const colWidths = new Array(sheet.cols).fill(emptyW);
  const populatedKeys = Object.keys(sheet.cells || {});
  const colMaxVisual = new Array(sheet.cols).fill(0);
  populatedKeys.forEach((k) => {
    const mergeInfo = mergeMasterMap.get(k);
    if (mergeInfo && mergeInfo.colspan > 1) return;
    const parts = k.split(',');
    const r = parseInt(parts[0], 10);
    const c = parseInt(parts[1], 10);
    if (r < 0 || r >= scanRows || c < 0 || c >= sheet.cols) return;
    const disp = getDisp(r, c);
    if (!disp) return;
    const vw = estimateTextVisualWidth(disp);
    if (vw > colMaxVisual[c]) colMaxVisual[c] = vw;
  });
  const explicitWidths = sheet.colWidths || {};
  for (let c = 0; c < sheet.cols; c++) {
    if (explicitWidths[c]) {
      colWidths[c] = Math.max(48, Math.min(maxW, Number(explicitWidths[c])));
    } else if (colMaxVisual[c] > 0) {
      const pad = isMobile ? 26 : 28;
      colWidths[c] = Math.max(minW, Math.min(isMobile ? 210 : 260, Math.round(colMaxVisual[c] * 8.4 + pad)));
    }
  }

  let html = '<thead><tr><th class="corner-header"></th>';
  for (let c = 0; c < sheet.cols; c++) {
    const activeCls = c === selectedCol ? 'active-header' : '';
    const w = colWidths[c];
    html += `<th class="${activeCls}" data-col="${c}" style="width:${w}px;min-width:${w}px">${colIdxToName(c)}</th>`;
  }
  html += '</tr></thead><tbody>';

  const rowHeights = sheet.rowHeights || {};
  for (let r = 0; r < sheet.rows; r++) {
    if (excelFilterEnabled && excelFilterCol >= 0 && excelFilterValue && r > 0) {
      const fv = String(getEval(r, excelFilterCol) ?? '').toLowerCase();
      if (!fv.includes(excelFilterValue.toLowerCase())) continue;
    }
    const rowActiveCls = r === selectedRow ? 'active-header' : '';
    const rhStyle = rowHeights[r] ? ` style="height:${rowHeights[r]}px"` : '';
    html += `<tr${rhStyle}><th class="row-header ${rowActiveCls}" data-row="${r}">${r + 1}</th>`;

    for (let c = 0; c < sheet.cols; c++) {
      const key = `${r},${c}`;
      if (mergeCoveredSet.has(key)) continue;

      const cell = getCellObj(sheet, r, c);
      const disp = getDisp(r, c);
      const isSelected = r === selectedRow && c === selectedCol;
      const isNum = typeof getEval(r, c) === 'number';
      const mergeInfo = mergeMasterMap.get(key);
      const mergeAttrs = mergeInfo
        ? `${mergeInfo.colspan > 1 ? ` colspan="${mergeInfo.colspan}"` : ''}${mergeInfo.rowspan > 1 ? ` rowspan="${mergeInfo.rowspan}"` : ''}`
        : '';

      let styleStr = '';
      if (cell) {
        if (cell.bg) styleStr += `background-color:${cell.bg};`;
        if (cell.color) styleStr += `color:${cell.color};`;
        if (cell.bold) styleStr += `font-weight:700;`;
        if (cell.italic) styleStr += `font-style:italic;`;
        const deco = [];
        if (cell.underline) deco.push('underline');
        if (cell.strike) deco.push('line-through');
        if (deco.length) styleStr += `text-decoration:${deco.join(' ')};`;
        if (cell.font) {
          const safeFont = String(cell.font).replace(/['"\\;]/g, '');
          if (safeFont) styleStr += `font-family:'${safeFont}', sans-serif;`;
        }
        if (cell.fontSize) styleStr += `font-size:${cell.fontSize};`;
        if (cell.borders) {
          if (cell.borders.top) styleStr += `border-top:${cell.borders.top};`;
          if (cell.borders.right) styleStr += `border-right:${cell.borders.right};`;
          if (cell.borders.bottom) styleStr += `border-bottom:${cell.borders.bottom};`;
          if (cell.borders.left) styleStr += `border-left:${cell.borders.left};`;
        } else if (cell.border) {
          styleStr += `border:1.5px solid #323130;`;
        }
        if (cell.align) {
          styleStr += `text-align:${cell.align};`;
        } else if (isNum) {
          styleStr += `text-align:right;`;
        }
        if (cell.vAlign) styleStr += `vertical-align:${cell.vAlign};`;
        if (cell.wrapText) styleStr += `white-space:pre-wrap;word-break:break-word;line-height:1.35;`;
      } else if (isNum) {
        styleStr += `text-align:right;`;
      }

      const hasFormula = cell && String(cell.raw).startsWith('=');
      const hasNote = cell && cell.note;
      const titleParts = [];
      if (hasFormula) titleParts.push(`수식: ${cell.raw}`);
      if (hasNote) titleParts.push(`메모: ${cell.note}`);
      const titleAttr = titleParts.length ? `title="${escapeHtml(titleParts.join(' | '))}"` : '';
      const filterBtn = (excelFilterEnabled && r === 0)
        ? `<button type="button" class="excel-filter-btn" onclick="event.stopPropagation(); promptExcelColumnFilter(${c});" title="열 필터">▾</button>`
        : '';

      const cellInner = (cell && cell.link)
        ? `<a href="${escapeHtml(cell.link)}" target="_blank" rel="noopener" style="color:#2563eb;text-decoration:underline;">${escapeHtml(disp)}</a>`
        : escapeHtml(disp);

      html += `<td class="excel-cell ${isSelected ? 'selected-cell' : ''}" data-r="${r}" data-c="${c}"${mergeAttrs} style="${styleStr}${hasNote ? 'border-top:2px solid #f59e0b;' : ''}" ${titleAttr}>${cellInner}${filterBtn}</td>`;
    }
    html += '</tr>';
  }
  html += '</tbody>';

  table.innerHTML = html;

  table.onclick = (e) => {
    if (window.OfficePinchZoom && window.OfficePinchZoom.shouldIgnoreTap && window.OfficePinchZoom.shouldIgnoreTap()) {
      return;
    }
    const td = e.target.closest('td.excel-cell');
    if (!td) return;
    const r = parseInt(td.dataset.r, 10);
    const c = parseInt(td.dataset.c, 10);
    if (window.OfficeQuickInput && window.OfficeQuickInput.isTapRefActive && window.OfficeQuickInput.isTapRefActive()) {
      window.OfficeQuickInput.handleGridCellTap(r, c);
      return;
    }
    if (editingCellInput && (r !== selectedRow || c !== selectedCol)) {
      commitInlineCellEdit();
    }
    if (excelFormatPainterStyle) {
      applyExcelFormatPainterTo(r, c);
      return;
    }
    selectExcelCell(r, c);
  };

  table.ondblclick = (e) => {
    if (window.OfficePinchZoom && window.OfficePinchZoom.shouldIgnoreTap && window.OfficePinchZoom.shouldIgnoreTap()) {
      return;
    }
    const td = e.target.closest('td.excel-cell');
    if (!td) return;
    const r = parseInt(td.dataset.r, 10);
    const c = parseInt(td.dataset.c, 10);
    selectExcelCell(r, c);
    openInlineCellEditor(td, r, c);
  };
}

function selectExcelCell(r, c) {
  if (window.OfficeQuickInput && window.OfficeQuickInput.handleGridCellTap && window.OfficeQuickInput.handleGridCellTap(r, c)) {
    return;
  }
  const sheet = getActiveSheet();
  selectedRow = Math.max(0, Math.min(sheet.rows - 1, r));
  selectedCol = Math.max(0, Math.min(sheet.cols - 1, c));

  const table = document.getElementById('excelGridTable');
  table.querySelectorAll('.selected-cell').forEach((el) => el.classList.remove('selected-cell'));
  table.querySelectorAll('.active-header').forEach((el) => el.classList.remove('active-header'));

  const targetTd = table.querySelector(`td.excel-cell[data-r="${selectedRow}"][data-c="${selectedCol}"]`);
  if (targetTd) {
    targetTd.classList.add('selected-cell');
    targetTd.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }

  const colTh = table.querySelector(`thead th[data-col="${selectedCol}"]`);
  if (colTh) colTh.classList.add('active-header');
  const rowTh = table.querySelector(`tbody th[data-row="${selectedRow}"]`);
  if (rowTh) rowTh.classList.add('active-header');

  updateExcelFormulaBarAndStats();
  window.dispatchEvent(new CustomEvent('newoffice:cellselect', { detail: { r: selectedRow, c: selectedCol } }));
}

function openInlineCellEditor(td, r, c, initialChar = null) {
  if (editingCellInput) commitInlineCellEdit();

  const sheet = getActiveSheet();
  const cell = getCellObj(sheet, r, c);
  const currentRaw = initialChar !== null ? initialChar : (cell ? cell.raw : '');

  const input = document.createElement('input');
  input.type = 'text';
  input.className = 'excel-cell-editor';
  input.value = currentRaw;

  td.appendChild(input);
  input.focus();
  if (initialChar === null) {
    input.select();
  } else {
    input.setSelectionRange(input.value.length, input.value.length);
  }

  editingCellInput = { input, r, c };
  document.getElementById('statusReadyText').textContent = '입력';

  input.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      commitInlineCellEdit();
      selectExcelCell(r + 1, c);
    } else if (e.key === 'Tab') {
      e.preventDefault();
      commitInlineCellEdit();
      selectExcelCell(r, c + (e.shiftKey ? -1 : 1));
    } else if (e.key === 'Escape') {
      e.preventDefault();
      editingCellInput = null;
      document.getElementById('statusReadyText').textContent = '준비';
      renderExcelGrid();
    }
  });

  input.addEventListener('blur', () => {
    if (editingCellInput) commitInlineCellEdit();
  });
}

function commitInlineCellEdit() {
  if (!editingCellInput) return;
  const { input, r, c } = editingCellInput;
  const val = input.value;
  editingCellInput = null;
  document.getElementById('statusReadyText').textContent = '준비';
  setCellRawValue(r, c, val, true);
}

function updateExcelFormulaBarAndStats() {
  const sheet = getActiveSheet();
  const addr = cellCoordToAddr(selectedRow, selectedCol);
  const addrBox = document.getElementById('excelCellAddressBox');
  if (addrBox) addrBox.textContent = addr;

  const cell = getCellObj(sheet, selectedRow, selectedCol);
  const formulaInput = document.getElementById('excelFormulaInput');
  if (formulaInput && document.activeElement !== formulaInput) {
    formulaInput.value = cell ? cell.raw : '';
  }

  let sum = 0;
  let count = 0;
  Object.keys(sheet.cells).forEach((k) => {
    const [r, c] = k.split(',').map(Number);
    const val = evaluateCellValue(sheet, r, c);
    if (typeof val === 'number' && !isNaN(val)) {
      sum += val;
      count++;
    }
  });
  const avg = count > 0 ? Math.round(sum / count) : 0;

  if (currentMode === 'excel') {
    document.getElementById('statusReadyText').textContent = '준비';
    document.getElementById('statusContextInfo').textContent =
      `셀 ${addr}  ·  시트 ${activeSheetIdx + 1} / ${excelSheets.length}`;
    document.getElementById('statusMetricsText').innerHTML =
      `평균: ${avg.toLocaleString('ko-KR')} &nbsp;&nbsp;&nbsp; 개수: ${count} &nbsp;&nbsp;&nbsp; 합계: ${sum.toLocaleString('ko-KR')}`;
  }
}

/* ---- Excel Ribbon Actions ---- */
function copyExcelCell() {
  const sheet = getActiveSheet();
  const cell = getCellObj(sheet, selectedRow, selectedCol);
  excelClipboard = cell ? JSON.parse(JSON.stringify(cell)) : { raw: '' };
  showToast(`${cellCoordToAddr(selectedRow, selectedCol)} 셀이 복사되었습니다.`);
}

function cutExcelCell() {
  copyExcelCell();
  setCellRawValue(selectedRow, selectedCol, '', true);
}

function pasteExcelCell() {
  if (!excelClipboard) {
    showToast('복사된 셀이 없습니다.');
    return;
  }
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  sheet.cells[`${selectedRow},${selectedCol}`] = JSON.parse(JSON.stringify(excelClipboard));
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelGrid();
  updateExcelFormulaBarAndStats();
}

function formatSelectedExcelCells(prop, value) {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  const key = `${selectedRow},${selectedCol}`;
  if (!sheet.cells[key]) sheet.cells[key] = { raw: '', comma: true };
  const cell = sheet.cells[key];

  if (prop === 'bold') cell.bold = !cell.bold;
  else if (prop === 'italic') cell.italic = !cell.italic;
  else if (prop === 'underline') cell.underline = !cell.underline;
  else if (prop === 'strike') cell.strike = !cell.strike;
  else if (prop === 'border') cell.border = !cell.border;
  else if (prop === 'wrapText') cell.wrapText = !cell.wrapText;
  else if (prop === 'font') cell.font = value;
  else if (prop === 'fontSize') cell.fontSize = value;
  else if (prop === 'align') cell.align = value;
  else if (prop === 'vAlign') cell.vAlign = value;
  else if (prop === 'color') cell.color = value;
  else if (prop === 'bg') cell.bg = value;
  else if (prop === 'comma') cell.comma = cell.comma === false ? true : false;
  else if (prop === 'clearStyle') {
    sheet.cells[key] = { raw: cell.raw || '', comma: true };
  }

  saveExcelState();
  renderExcelGrid();
}

function applyExcelNumberPreset(preset) {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  const key = `${selectedRow},${selectedCol}`;
  if (!sheet.cells[key]) sheet.cells[key] = { raw: '', comma: true };
  const cell = sheet.cells[key];

  if (preset === 'currency') {
    cell.numFmt = 'currency';
    cell.comma = true;
  } else if (preset === 'percent') {
    cell.numFmt = 'percent';
  } else if (preset === 'plain') {
    cell.numFmt = 'general';
    cell.comma = false;
  } else {
    cell.numFmt = 'general';
    cell.comma = true;
  }
  saveExcelState();
  renderExcelGrid();
}

function insertExcelRowAtCursor() {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  const newCells = {};
  Object.keys(sheet.cells).forEach((k) => {
    const [r, c] = k.split(',').map(Number);
    if (r >= selectedRow) {
      newCells[`${r + 1},${c}`] = sheet.cells[k];
    } else {
      newCells[k] = sheet.cells[k];
    }
  });
  sheet.cells = newCells;
  sheet.rows++;
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelGrid();
  updateExcelFormulaBarAndStats();
  showToast(`${selectedRow + 1}행 위에 새 행이 삽입되었습니다.`);
}

function deleteExcelRowAtCursor() {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  const deletedRow = selectedRow;
  const newCells = {};
  Object.keys(sheet.cells).forEach((k) => {
    const [r, c] = k.split(',').map(Number);
    if (r < deletedRow) {
      newCells[k] = sheet.cells[k];
    } else if (r > deletedRow) {
      newCells[`${r - 1},${c}`] = sheet.cells[k];
    }
  });
  sheet.cells = newCells;
  sheet.rows = Math.max(10, sheet.rows - 1);
  selectedRow = Math.max(0, Math.min(sheet.rows - 1, selectedRow));
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelGrid();
  updateExcelFormulaBarAndStats();
  showToast(`${deletedRow + 1}행이 삭제되었습니다.`);
}

function insertExcelColAtCursor() {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  const newCells = {};
  Object.keys(sheet.cells).forEach((k) => {
    const [r, c] = k.split(',').map(Number);
    if (c >= selectedCol) {
      newCells[`${r},${c + 1}`] = sheet.cells[k];
    } else {
      newCells[k] = sheet.cells[k];
    }
  });
  sheet.cells = newCells;
  sheet.cols++;
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelGrid();
  updateExcelFormulaBarAndStats();
  showToast(`${colIdxToName(selectedCol)}열 왼쪽에 새 열이 삽입되었습니다.`);
}

function sortExcelColumn(dir = 'asc') {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  // Collect data rows (skip row 0 header)
  let maxR = 0;
  Object.keys(sheet.cells).forEach((k) => {
    const [r] = k.split(',').map(Number);
    if (r > maxR) maxR = r;
  });
  if (maxR <= 1) return;

  const rowsData = [];
  for (let r = 1; r <= maxR; r++) {
    const rowMap = {};
    let hasVal = false;
    for (let c = 0; c < sheet.cols; c++) {
      if (sheet.cells[`${r},${c}`]) {
        rowMap[c] = sheet.cells[`${r},${c}`];
        if (rowMap[c].raw !== '') hasVal = true;
      }
    }
    if (hasVal) {
      rowsData.push({ r, sortVal: evaluateCellValue(sheet, r, selectedCol), rowMap });
    }
  }

  rowsData.sort((a, b) => {
    const va = a.sortVal;
    const vb = b.sortVal;
    if (typeof va === 'number' && typeof vb === 'number') {
      return dir === 'asc' ? va - vb : vb - va;
    }
    return dir === 'asc'
      ? String(va).localeCompare(String(vb), 'ko')
      : String(vb).localeCompare(String(va), 'ko');
  });

  // Keep row 0 header, rewrite rows 1..rowsData.length
  const newCells = {};
  for (let c = 0; c < sheet.cols; c++) {
    if (sheet.cells[`0,${c}`]) newCells[`0,${c}`] = sheet.cells[`0,${c}`];
  }
  rowsData.forEach((item, idx) => {
    const targetR = idx + 1;
    Object.keys(item.rowMap).forEach((c) => {
      newCells[`${targetR},${c}`] = item.rowMap[c];
    });
  });

  sheet.cells = newCells;
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelGrid();
  updateExcelFormulaBarAndStats();
  showToast(`${colIdxToName(selectedCol)}열 기준으로 정렬되었습니다.`);
}

function insertTodayInExcel() {
  const today = new Date().toISOString().slice(0, 10);
  setCellRawValue(selectedRow, selectedCol, today, true);
}

function toggleExcelGridlines() {
  showExcelGridlines = !showExcelGridlines;
  document.getElementById('excelGridToggleBtn')?.classList.toggle('active-toggle', showExcelGridlines);
  renderExcelGrid();
}

function toggleExcelHeaders() {
  showExcelHeaders = !showExcelHeaders;
  document.getElementById('excelHeaderToggleBtn')?.classList.toggle('active-toggle', showExcelHeaders);
  renderExcelGrid();
  showToast(showExcelHeaders ? '행/열 머리글 표시' : '행/열 머리글 숨김');
}

function toggleExcelFreezeTopRow() {
  freezeExcelTopRow = !freezeExcelTopRow;
  document.getElementById('excelFreezeBtn')?.classList.toggle('active-toggle', freezeExcelTopRow);
  renderExcelGrid();
  showToast(freezeExcelTopRow ? '첫 행 틀 고정이 활성화되었습니다.' : '틀 고정이 해제되었습니다.');
}

function toggleExcelShowFormulas() {
  excelShowFormulas = !excelShowFormulas;
  document.getElementById('excelShowFormulasBtn')?.classList.toggle('active-toggle', excelShowFormulas);
  renderExcelGrid();
  showToast(excelShowFormulas ? '수식 텍스트 표시 모드' : '계산 결과 표시 모드');
}

function toggleExcelFormatPainter() {
  const btn = document.getElementById('excelFormatPainterBtn');
  if (excelFormatPainterStyle) {
    excelFormatPainterStyle = null;
    btn?.classList.remove('active-toggle');
    showToast('서식 복사가 해제되었습니다.');
    return;
  }
  const src = getCellObj(getActiveSheet(), selectedRow, selectedCol) || {};
  excelFormatPainterStyle = {
    bold: src.bold, italic: src.italic, underline: src.underline, strike: src.strike,
    font: src.font, fontSize: src.fontSize, color: src.color, bg: src.bg,
    border: src.border, align: src.align, vAlign: src.vAlign, wrapText: src.wrapText,
    numFmt: src.numFmt, comma: src.comma, decimals: src.decimals,
  };
  btn?.classList.add('active-toggle');
  showToast('서식이 복사되었습니다. 적용할 셀을 클릭하세요.');
}

function applyExcelFormatPainterTo(r, c) {
  if (!excelFormatPainterStyle) return;
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  const key = `${r},${c}`;
  if (!sheet.cells[key]) sheet.cells[key] = { raw: '', comma: true };
  Object.assign(sheet.cells[key], excelFormatPainterStyle);
  excelFormatPainterStyle = null;
  document.getElementById('excelFormatPainterBtn')?.classList.remove('active-toggle');
  selectExcelCell(r, c);
  saveExcelState();
  renderExcelGrid();
  showToast(`${cellCoordToAddr(r, c)} 셀에 서식이 적용되었습니다.`);
}

function nudgeExcelFontSize(delta) {
  const cell = getCellObj(getActiveSheet(), selectedRow, selectedCol);
  const cur = parseFloat(cell?.fontSize || '12.5') || 12.5;
  const next = Math.max(9, Math.min(32, cur + delta));
  formatSelectedExcelCells('fontSize', `${next}px`);
}

function adjustExcelDecimals(delta) {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  const key = `${selectedRow},${selectedCol}`;
  if (!sheet.cells[key]) sheet.cells[key] = { raw: '', comma: true };
  const cell = sheet.cells[key];
  const cur = typeof cell.decimals === 'number' ? cell.decimals : 0;
  cell.decimals = Math.max(0, Math.min(6, cur + delta));
  saveExcelState();
  renderExcelGrid();
}

function deleteExcelColAtCursor() {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  const deletedCol = selectedCol;
  const newCells = {};
  Object.keys(sheet.cells).forEach((k) => {
    const [r, c] = k.split(',').map(Number);
    if (c < deletedCol) newCells[k] = sheet.cells[k];
    else if (c > deletedCol) newCells[`${r},${c - 1}`] = sheet.cells[k];
  });
  sheet.cells = newCells;
  sheet.cols = Math.max(5, sheet.cols - 1);
  selectedCol = Math.max(0, Math.min(sheet.cols - 1, selectedCol));
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelGrid();
  updateExcelFormulaBarAndStats();
  showToast(`${colIdxToName(deletedCol)}열이 삭제되었습니다.`);
}

function autoFitExcelColumn() {
  const sheet = getActiveSheet();
  let maxW = 90;
  for (let r = 0; r < Math.min(sheet.rows, 100); r++) {
    const disp = formatDisplayValue(sheet, r, selectedCol);
    if (disp) maxW = Math.max(maxW, Math.round(estimateTextVisualWidth(disp) * 9 + 30));
  }
  if (!sheet.colWidths) sheet.colWidths = {};
  sheet.colWidths[selectedCol] = Math.min(420, maxW);
  saveExcelState();
  renderExcelGrid();
  showToast(`${colIdxToName(selectedCol)}열 너비가 자동 조정되었습니다.`);
}

function toggleExcelMergePrompt() {
  const sheet = getActiveSheet();
  if (!sheet.merges) sheet.merges = [];
  const existingIdx = sheet.merges.findIndex((m) =>
    selectedRow >= m.r1 && selectedRow <= m.r2 && selectedCol >= m.c1 && selectedCol <= m.c2
  );
  if (existingIdx !== -1) {
    sheet.merges.splice(existingIdx, 1);
    saveExcelState();
    renderExcelGrid();
    showToast('선택된 병합이 해제되었습니다.');
    return;
  }
  const defRange = `${colIdxToName(selectedCol)}${selectedRow + 1}:${colIdxToName(Math.min(sheet.cols - 1, selectedCol + 1))}${selectedRow + 1}`;
  const input = prompt('병합할 셀 범위를 입력하세요 (예: A1:C1):', defRange);
  if (!input) return;
  const m = input.trim().toUpperCase().match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
  if (!m) {
    showToast('올바른 범위 형식(예: A1:C1)을 입력해 주세요.');
    return;
  }
  const letterToIdx = (s) => s.split('').reduce((acc, ch) => acc * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
  const c1 = Math.min(letterToIdx(m[1]), letterToIdx(m[3]));
  const c2 = Math.max(letterToIdx(m[1]), letterToIdx(m[3]));
  const r1 = Math.min(parseInt(m[2], 10) - 1, parseInt(m[4], 10) - 1);
  const r2 = Math.max(parseInt(m[2], 10) - 1, parseInt(m[4], 10) - 1);
  sheet.merges.push({ r1: Math.max(0, r1), c1: Math.max(0, c1), r2, c2 });
  saveExcelState();
  renderExcelGrid();
  showToast(`${m[1]}${m[2]}:${m[3]}${m[4]} 범위가 병합되었습니다.`);
}

function toggleExcelFilter() {
  excelFilterEnabled = !excelFilterEnabled;
  if (!excelFilterEnabled) {
    excelFilterCol = -1;
    excelFilterValue = '';
  }
  document.getElementById('excelFilterBtn')?.classList.toggle('active-toggle', excelFilterEnabled);
  renderExcelGrid();
  showToast(excelFilterEnabled ? '1행에 필터 버튼(▾)이 활성화되었습니다.' : '필터가 해제되었습니다.');
}

function promptExcelColumnFilter(colIdx) {
  const val = prompt(`${colIdxToName(colIdx)}열 필터 검색어 (비워두면 필터 해제):`, excelFilterCol === colIdx ? excelFilterValue : '');
  if (val === null) return;
  excelFilterCol = val.trim() ? colIdx : -1;
  excelFilterValue = val.trim();
  renderExcelGrid();
}

function applyExcelConditionalFormat() {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  let count = 0;
  for (let r = 1; r < sheet.rows; r++) {
    const val = evaluateCellValue(sheet, r, selectedCol);
    if (typeof val !== 'number') continue;
    const key = `${r},${selectedCol}`;
    if (!sheet.cells[key]) sheet.cells[key] = { raw: String(val), comma: true };
    if (val < 0) {
      sheet.cells[key].bg = '#fee2e2';
      sheet.cells[key].color = '#991b1b';
    } else if (val > 0) {
      sheet.cells[key].bg = '#dcfce7';
      sheet.cells[key].color = '#166534';
    }
    count++;
  }
  saveExcelState();
  renderExcelGrid();
  showToast(`${colIdxToName(selectedCol)}열 숫자 ${count}개에 조건부 서식(음수 빨강/양수 초록)을 적용했습니다.`);
}

function duplicateActiveExcelSheet() {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const src = getActiveSheet();
  const copy = JSON.parse(JSON.stringify(src));
  copy.name = `${src.name}_복사`;
  excelSheets.splice(activeSheetIdx + 1, 0, copy);
  activeSheetIdx++;
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelWorkspace();
  showToast(`'${copy.name}' 시트가 복제되었습니다.`);
}

function insertNowInExcel() {
  const now = new Date();
  const str = `${now.toISOString().slice(0, 10)} ${now.toTimeString().slice(0, 5)}`;
  setCellRawValue(selectedRow, selectedCol, str, true);
}

function insertExcelNote() {
  const sheet = getActiveSheet();
  const key = `${selectedRow},${selectedCol}`;
  const cur = sheet.cells[key]?.note || '';
  const note = prompt('셀 메모 입력 (비워두면 삭제):', cur);
  if (note === null) return;
  if (!sheet.cells[key]) sheet.cells[key] = { raw: '', comma: true };
  if (note.trim()) sheet.cells[key].note = note.trim();
  else delete sheet.cells[key].note;
  saveExcelState();
  renderExcelGrid();
}

function insertExcelLink() {
  const url = prompt('연결할 URL을 입력하세요:', 'https://');
  if (!url || url === 'https://') return;
  const sheet = getActiveSheet();
  const key = `${selectedRow},${selectedCol}`;
  if (!sheet.cells[key]) sheet.cells[key] = { raw: url, comma: true };
  if (!sheet.cells[key].raw) sheet.cells[key].raw = url;
  sheet.cells[key].link = url.trim();
  saveExcelState();
  renderExcelGrid();
}

function removeExcelDuplicateRows() {
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  const sheet = getActiveSheet();
  const seen = new Set();
  const kept = [];
  let maxR = 0;
  Object.keys(sheet.cells).forEach((k) => {
    const r = Number(k.split(',')[0]);
    if (r > maxR) maxR = r;
  });
  let removed = 0;
  for (let r = 0; r <= maxR; r++) {
    const rowObj = {};
    const sigParts = [];
    let any = false;
    for (let c = 0; c < sheet.cols; c++) {
      const cell = sheet.cells[`${r},${c}`];
      if (cell) {
        rowObj[c] = cell;
        if (String(cell.raw || '').trim()) any = true;
      }
      sigParts.push(String(cell?.raw ?? '').trim());
    }
    if (!any) continue;
    const sig = sigParts.join('||');
    if (r > 0 && seen.has(sig)) { removed++; continue; }
    seen.add(sig);
    kept.push(rowObj);
  }
  const newCells = {};
  kept.forEach((rowObj, idx) => {
    Object.keys(rowObj).forEach((c) => { newCells[`${idx},${c}`] = rowObj[c]; });
  });
  sheet.cells = newCells;
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelGrid();
  showToast(`중복 행 ${removed}개를 제거했습니다.`);
}

function splitExcelTextToColumns() {
  const sheet = getActiveSheet();
  const cell = getCellObj(sheet, selectedRow, selectedCol);
  if (!cell || !cell.raw) {
    showToast('분리할 텍스트가 있는 셀을 선택하세요.');
    return;
  }
  const delim = prompt('구분 기호를 입력하세요 (예: , 또는 / 또는 공백):', ',');
  if (delim === null) return;
  const parts = String(cell.raw).split(delim || ' ').map((s) => s.trim());
  if (parts.length < 2) {
    showToast('구분 기호로 분리된 항목이 없습니다.');
    return;
  }
  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  parts.forEach((p, idx) => {
    const tc = selectedCol + idx;
    if (tc >= sheet.cols) sheet.cols = tc + 1;
    sheet.cells[`${selectedRow},${tc}`] = { raw: p, comma: true };
  });
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelGrid();
  showToast(`${parts.length}개 열로 분리했습니다.`);
}

function recalculateExcelSheet() {
  invalidateHyperFormulaCache();
  renderExcelGrid();
  updateExcelFormulaBarAndStats();
  showToast('시트 수식을 모두 재계산했습니다.');
}

/* ---- Excel SVG Chart Modal ---- */
function openExcelChartModal(type = 'bar') {
  const modal = document.getElementById('excelChartModal');
  if (!modal) return;
  modal.classList.remove('hidden');
  renderExcelChartModal(type);
}

function closeExcelChartModal() {
  document.getElementById('excelChartModal')?.classList.add('hidden');
}

function renderExcelChartModal(type = 'bar') {
  const host = document.getElementById('excelChartSvgHost');
  const meta = document.getElementById('excelChartMeta');
  if (!host) return;
  ['bar', 'line', 'pie'].forEach((t) => {
    document.getElementById(`xlChartType${t[0].toUpperCase() + t.slice(1)}`)?.classList.toggle('primary', t === type);
  });

  const sheet = getActiveSheet();
  const labels = [];
  const values = [];
  let maxR = 0;
  Object.keys(sheet.cells).forEach((k) => { maxR = Math.max(maxR, Number(k.split(',')[0])); });

  // Detect label col (col 0) and first numeric col (prefer selectedCol if numeric)
  let valCol = -1;
  const candidateCols = [selectedCol, 2, 3, 1, 4];
  for (const cc of candidateCols) {
    if (cc < 0 || cc >= sheet.cols) continue;
    let numCount = 0;
    for (let r = 1; r <= Math.min(maxR, 20); r++) {
      if (typeof evaluateCellValue(sheet, r, cc) === 'number') numCount++;
    }
    if (numCount > 0) { valCol = cc; break; }
  }
  if (valCol === -1) {
    host.innerHTML = '<div style="color:#64748b;font-size:13px;">차트를 그릴 숫자 데이터 열을 찾지 못했습니다.</div>';
    return;
  }
  for (let r = 1; r <= Math.min(maxR, 14); r++) {
    const lbl = String(evaluateCellValue(sheet, r, 0) ?? '').trim();
    const v = evaluateCellValue(sheet, r, valCol);
    if (typeof v === 'number' && lbl && !lbl.includes('합계') && !lbl.includes('총계')) {
      labels.push(lbl.slice(0, 12));
      values.push(v);
    }
  }
  if (!values.length) {
    host.innerHTML = '<div style="color:#64748b;font-size:13px;">유효한 항목/숫자 행이 부족합니다.</div>';
    return;
  }
  if (meta) meta.textContent = `기준: A열(항목) · ${colIdxToName(valCol)}열(${String(evaluateCellValue(sheet, 0, valCol) || '값')})`;

  const W = 600, H = 280, padL = 56, padR = 20, padT = 20, padB = 46;
  const plotW = W - padL - padR;
  const plotH = H - padT - padB;
  const maxVal = Math.max(1, ...values.map((v) => Math.abs(v)));
  const colors = ['#1e6b40', '#2b579a', '#b7472a', '#d97706', '#6d28d9', '#0891b2', '#be123c', '#059669'];

  if (type === 'pie') {
    const total = values.reduce((a, b) => a + Math.max(0, b), 0) || 1;
    const cx = 190, cy = 140, rad = 104;
    let angle = -Math.PI / 2;
    let slices = '';
    let legend = '';
    values.forEach((v, i) => {
      const frac = Math.max(0, v) / total;
      const next = angle + frac * Math.PI * 2;
      const x1 = cx + rad * Math.cos(angle), y1 = cy + rad * Math.sin(angle);
      const x2 = cx + rad * Math.cos(next), y2 = cy + rad * Math.sin(next);
      const large = frac > 0.5 ? 1 : 0;
      const col = colors[i % colors.length];
      slices += `<path d="M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${rad} ${rad} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z" fill="${col}" stroke="#fff" stroke-width="2"/>`;
      if (i < 10) {
        legend += `<rect x="340" y="${26 + i * 24}" width="12" height="12" rx="3" fill="${col}"/><text x="358" y="${36 + i * 24}" font-size="12" fill="#334155">${escapeHtml(labels[i])} (${Math.round(frac * 100)}%)</text>`;
      }
      angle = next;
    });
    host.innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="100%" style="max-width:620px;height:auto;">${slices}${legend}</svg>`;
    return;
  }

  let body = `<line x1="${padL}" y1="${padT + plotH}" x2="${padL + plotW}" y2="${padT + plotH}" stroke="#94a3b8"/>`;
  if (type === 'bar') {
    const bw = Math.max(14, (plotW / values.length) * 0.62);
    const step = plotW / values.length;
    values.forEach((v, i) => {
      const bh = (Math.max(0, v) / maxVal) * plotH;
      const x = padL + i * step + (step - bw) / 2;
      const y = padT + plotH - bh;
      body += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" rx="4" fill="${colors[i % colors.length]}"/>`;
      body += `<text x="${(x + bw / 2).toFixed(1)}" y="${Math.max(14, y - 5).toFixed(1)}" font-size="10" text-anchor="middle" fill="#1e293b">${Math.round(v).toLocaleString()}</text>`;
      body += `<text x="${(x + bw / 2).toFixed(1)}" y="${padT + plotH + 18}" font-size="10" text-anchor="middle" fill="#475569">${escapeHtml(labels[i])}</text>`;
    });
  } else {
    const step = values.length > 1 ? plotW / (values.length - 1) : plotW;
    const pts = values.map((v, i) => `${(padL + i * step).toFixed(1)},${(padT + plotH - (Math.max(0, v) / maxVal) * plotH).toFixed(1)}`).join(' ');
    body += `<polyline points="${pts}" fill="none" stroke="#1e6b40" stroke-width="3" stroke-linejoin="round"/>`;
    values.forEach((v, i) => {
      const x = padL + i * step;
      const y = padT + plotH - (Math.max(0, v) / maxVal) * plotH;
      body += `<circle cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="4.5" fill="#1e6b40" stroke="#fff" stroke-width="2"/>`;
      body += `<text x="${x.toFixed(1)}" y="${Math.max(14, y - 8).toFixed(1)}" font-size="10" text-anchor="middle" fill="#1e293b">${Math.round(v).toLocaleString()}</text>`;
      body += `<text x="${x.toFixed(1)}" y="${padT + plotH + 18}" font-size="10" text-anchor="middle" fill="#475569">${escapeHtml(labels[i])}</text>`;
    });
  }
  host.innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="100%" style="max-width:620px;height:auto;">${body}</svg>`;
}

/* ---- Shared Find & Replace (Excel & Word) ---- */
function openFindReplaceModal(mode) {
  findReplaceMode = mode || (currentMode === 'word' ? 'word' : 'excel');
  findReplaceCursor = { r: 0, c: -1, wordIdx: 0 };
  const title = document.getElementById('findReplaceTitle');
  if (title) title.textContent = findReplaceMode === 'word' ? 'Word 찾기 및 바꾸기' : 'Excel 찾기 및 바꾸기';
  document.getElementById('findReplaceStatus').textContent = '';
  document.getElementById('officeFindReplaceModal')?.classList.remove('hidden');
  setTimeout(() => document.getElementById('findQueryInput')?.focus(), 40);
}

function closeFindReplaceModal() {
  document.getElementById('officeFindReplaceModal')?.classList.add('hidden');
}

function runFindNext() {
  const q = document.getElementById('findQueryInput')?.value || '';
  const status = document.getElementById('findReplaceStatus');
  if (!q) return;
  if (findReplaceMode === 'excel') {
    const sheet = getActiveSheet();
    const keys = Object.keys(sheet.cells).sort((a, b) => {
      const [r1, c1] = a.split(',').map(Number);
      const [r2, c2] = b.split(',').map(Number);
      return r1 !== r2 ? r1 - r2 : c1 - c2;
    });
    const ql = q.toLowerCase();
    for (let pass = 0; pass < 2; pass++) {
      for (const k of keys) {
        const [r, c] = k.split(',').map(Number);
        if (pass === 0 && (r < findReplaceCursor.r || (r === findReplaceCursor.r && c <= findReplaceCursor.c))) continue;
        const val = String(sheet.cells[k]?.raw ?? '');
        if (val.toLowerCase().includes(ql)) {
          findReplaceCursor = { r, c, wordIdx: 0 };
          selectExcelCell(r, c);
          if (status) status.textContent = `찾음: ${cellCoordToAddr(r, c)} (${val.slice(0, 30)})`;
          return;
        }
      }
      findReplaceCursor = { r: 0, c: -1, wordIdx: 0 };
    }
    if (status) status.textContent = `'${q}' 검색 결과가 없습니다.`;
  } else {
    const ed = document.getElementById('wordPageEditor');
    if (!ed) return;
    ed.focus();
    const found = window.find ? window.find(q, false, false, true, false, false, false) : false;
    if (status) status.textContent = found ? `'${q}' 위치를 선택했습니다.` : `'${q}' 검색 결과가 없습니다.`;
  }
}

function runReplaceOne() {
  const q = document.getElementById('findQueryInput')?.value || '';
  const rep = document.getElementById('replaceValueInput')?.value ?? '';
  const status = document.getElementById('findReplaceStatus');
  if (!q) return;
  if (findReplaceMode === 'excel') {
    const sheet = getActiveSheet();
    const key = `${selectedRow},${selectedCol}`;
    const cell = sheet.cells[key];
    if (cell && String(cell.raw || '').toLowerCase().includes(q.toLowerCase())) {
      if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
      cell.raw = String(cell.raw).replace(new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'i'), rep);
      invalidateHyperFormulaCache();
      saveExcelState();
      renderExcelGrid();
      if (status) status.textContent = `${cellCoordToAddr(selectedRow, selectedCol)} 셀을 변경했습니다.`;
    }
    runFindNext();
  } else {
    const sel = window.getSelection();
    if (sel && sel.toString().toLowerCase() === q.toLowerCase()) {
      document.execCommand('insertText', false, rep);
      saveWordState();
      if (status) status.textContent = `'${q}' → '${rep}' 변경 완료`;
    }
    runFindNext();
  }
}

function runReplaceAll() {
  const q = document.getElementById('findQueryInput')?.value || '';
  const rep = document.getElementById('replaceValueInput')?.value ?? '';
  const status = document.getElementById('findReplaceStatus');
  if (!q) return;
  const rx = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
  if (findReplaceMode === 'excel') {
    if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
    const sheet = getActiveSheet();
    let count = 0;
    Object.keys(sheet.cells).forEach((k) => {
      const raw = String(sheet.cells[k]?.raw ?? '');
      if (rx.test(raw)) {
        rx.lastIndex = 0;
        sheet.cells[k].raw = raw.replace(rx, () => { count++; return rep; });
      }
    });
    invalidateHyperFormulaCache();
    saveExcelState();
    renderExcelGrid();
    if (status) status.textContent = `총 ${count}건을 모두 바꿨습니다.`;
  } else {
    const ed = document.getElementById('wordPageEditor');
    if (!ed) return;
    let count = 0;
    const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, null);
    let node;
    while ((node = walker.nextNode())) {
      if (rx.test(node.nodeValue)) {
        rx.lastIndex = 0;
        node.nodeValue = node.nodeValue.replace(rx, () => { count++; return rep; });
      }
    }
    saveWordState();
    updateWordCounters();
    if (status) status.textContent = `총 ${count}건을 모두 바꿨습니다.`;
  }
}

function insertExcelFunction(fnName) {
  const startR = 1;
  const endR = Math.max(1, selectedRow);
  const colLetter = colIdxToName(selectedCol);
  const formula = `=${fnName}(${colLetter}${startR + 1}:${colLetter}${endR})`;
  setCellRawValue(selectedRow, selectedCol, formula, true);
  showToast(`${cellCoordToAddr(selectedRow, selectedCol)} 셀에 ${formula} 수식이 입력되었습니다.`);
}

function addExcelRows(count = 10) {
  const sheet = getActiveSheet();
  sheet.rows += count;
  saveExcelState();
  renderExcelGrid();
  showToast(`행 ${count}개가 추가되었습니다.`);
}

function addExcelCols(count = 5) {
  const sheet = getActiveSheet();
  sheet.cols += count;
  saveExcelState();
  renderExcelGrid();
  showToast(`열 ${count}개가 추가되었습니다.`);
}

function populateSheetFromAOA(sheetName, aoa, headerColor = '#217346') {
  const rows = Math.max(40, aoa.length + 18);
  const cols = Math.max(14, (aoa[0]?.length || 8) + 5);
  const sheet = createBlankExcelSheet(sheetName, rows, cols);

  for (let r = 0; r < aoa.length; r++) {
    for (let c = 0; c < aoa[r].length; c++) {
      const val = aoa[r][c];
      if (val === undefined || val === null || val === '') continue;
      const isHeader = r === 0;
      const isTotalRow = r === aoa.length - 1 && String(aoa[r][0]).includes('합계');
      sheet.cells[`${r},${c}`] = {
        raw: String(val),
        bold: isHeader || isTotalRow,
        bg: isHeader ? headerColor : (isTotalRow ? '#e6f2ec' : ''),
        color: isHeader ? '#ffffff' : '#201f1e',
        align: isHeader ? 'center' : (typeof val === 'number' || String(val).startsWith('=') ? 'right' : 'left'),
        comma: true
      };
    }
  }
  return sheet;
}

function loadExcelSample(type, silent = false) {
  let aoa = [];
  let sheetName = 'Sheet1';
  let docTitle = '2026_월간예산_가계부';

  if (type === 'budget') {
    sheetName = '월간예산_가계부';
    docTitle = '2026_월간예산_가계부';
    aoa = [
      ['항목 구분', '세부 지출 내역', '월 예산 (원)', '실제 지출 (원)', '잔여 예산 (수식)', '비고 / 결제수단'],
      ['고정지출', '통신비 및 인터넷 요금', 85000, 82000, '=C2-D2', '자동이체'],
      ['고정지출', 'MS 365 오피스 구독료 해지!', 11900, 0, '=C3-D3', '웹 오피스 전환 100% 절감'],
      ['변동생활비', '식비 / 마트 장보기', 600000, 535000, '=C4-D4', '신용카드'],
      ['변동생활비', '교통비 / 차량 주유비', 200000, 185000, '=C5-D5', '체크카드'],
      ['문화/자기계발', '도서 구입 및 운동', 150000, 120000, '=C6-D6', ''],
      ['저축/투자', '미국 배당 ETF 정기 적립', 1000000, 1000000, '=C7-D7', '자동매수 완료'],
      ['합계', '월간 총계 (자동 수식 계산)', '=SUM(C2:C7)', '=SUM(D2:D7)', '=SUM(E2:E7)', '수식: =SUM(C2:C7)']
    ];
  } else if (type === 'invoice') {
    sheetName = '거래명세서';
    docTitle = '표준_거래명세서';
    aoa = [
      ['품목코드', '품목명 / 규격', '수량', '단가 (원)', '공급가액 (수식)', '부가세 10% (수식)', '합계금액 (수식)'],
      ['ITM-101', '비즈니스 노트북 16GB / 512GB', 2, 1250000, '=C2*D2', '=E2*0.1', '=E2+F2'],
      ['ITM-102', '27인치 4K UHD 모니터', 2, 420000, '=C3*D3', '=E3*0.1', '=E3+F3'],
      ['ITM-103', '무선 저소음 키보드/마우스 세트', 4, 65000, '=C4*D4', '=E4*0.1', '=E4+F4'],
      ['ITM-104', 'USB-C 멀티 도킹 스테이션', 2, 89000, '=C5*D5', '=E5*0.1', '=E5+F5'],
      ['합계', '총 청구 금액', '=SUM(C2:C5)', '', '=SUM(E2:E5)', '=SUM(F2:F5)', '=SUM(G2:G5)']
    ];
  } else if (type === 'calc') {
    sheetName = '복리수익_시뮬레이션';
    docTitle = '자산_복리수익_계산표';
    aoa = [
      ['투자 연차', '기초 투자금 (원)', '연간 추가납입 (원)', '연 목표수익률 (%)', '연말 평가금액 (수식)', '순수익금 (수식)'],
      [1, 20000000, 12000000, 12, '=(B2+C2)*1.12', '=E2-(B2+C2)'],
      [2, '=E2', 12000000, 12, '=(B3+C3)*1.12', '=E3-(B3+C3)'],
      [3, '=E3', 12000000, 12, '=(B4+C4)*1.12', '=E4-(B4+C4)'],
      [4, '=E4', 12000000, 12, '=(B5+C5)*1.12', '=E5-(B5+C5)'],
      [5, '=E5', 12000000, 12, '=(B6+C6)*1.12', '=E6-(B6+C6)'],
      ['합계', '5년 누적 성과', '=SUM(C2:C6)', '', '=MAX(E2:E6)', '=SUM(F2:F6)']
    ];
  } else if (type === 'formulas') {
    sheetName = '실무함수_종합데모';
    docTitle = '엑셀_400함수_실무데모';
    aoa = [
      ['사번 코드', '성명', '소속 부서', '실적 금액 (원)', '목표 달성 (IF)', '부서코드 (LEFT)', '함수 검증 항목', '실제 수식 계산 결과'],
      ['EMP-101', '김민준', '영업팀', 85000000, '=IF(D2>=50000000,"달성","미달")', '=LEFT(A2,3)', '1. 영업팀 실적 합계 (SUMIF)', '=SUMIF(C2:C6,"영업팀",D2:D6)'],
      ['EMP-102', '이서연', '기획팀', 42000000, '=IF(D3>=50000000,"달성","미달")', '=LEFT(A3,3)', '2. 영업팀 인원수 (COUNTIF)', '=COUNTIF(C2:C6,"영업팀")'],
      ['EMP-103', '박도윤', '영업팀', 96000000, '=IF(D4>=50000000,"달성","미달")', '=LEFT(A4,3)', '3. EMP-103 실적 조회 (VLOOKUP)', '=VLOOKUP("EMP-103",A2:D6,4,0)'],
      ['EMP-104', '최지우', '개발팀', 64000000, '=IF(D5>=50000000,"달성","미달")', '=LEFT(A5,3)', '4. 박도윤 부서 조회 (XLOOKUP)', '=XLOOKUP("박도윤",B2:B6,C2:C6,"없음")'],
      ['EMP-105', '정하은', '영업팀', 73000000, '=IF(D6>=50000000,"달성","미달")', '=LEFT(A6,3)', '5. 전체 실적 중앙값 (MEDIAN)', '=MEDIAN(D2:D6)'],
      ['합계', '전체 집계', '=COUNTA(B2:B6)', '=SUM(D2:D6)', '=AVERAGE(D2:D6)', '=TODAY()', '6. 최고 실적자 금액 (MAX)', '=MAX(D2:D6)']
    ];
  }

  invalidateHyperFormulaCache();
  excelSheets = [populateSheetFromAOA(sheetName, aoa)];
  activeSheetIdx = 0;
  selectedRow = 1;
  selectedCol = 2;
  document.getElementById('docTitleInput').value = docTitle;
  saveExcelState();
  renderExcelWorkspace();
  if (!silent) showToast(`'${sheetName}' 서식이 적용되었습니다.`);
}

/* ---- Global Keyboard Navigation ---- */
function handleGlobalKeyDown(e) {
  const activeEl = document.activeElement;
  const tag = activeEl?.tagName;
  const isWordEditor = activeEl?.id === 'wordPageEditor';
  const isFormField = tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || (activeEl?.isContentEditable && !isWordEditor);

  if ((e.ctrlKey || e.metaKey) && e.key === 'F1') {
    e.preventDefault();
    toggleRibbonDeck();
    return;
  }

  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
    e.preventDefault();
    downloadCurrentDocument();
    return;
  }

  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'h' && (currentMode === 'excel' || currentMode === 'word')) {
    e.preventDefault();
    openFindReplaceModal(currentMode);
    return;
  }

  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f' && (currentMode === 'excel' || currentMode === 'word')) {
    e.preventDefault();
    openFindReplaceModal(currentMode);
    return;
  }

  const hasOpenModal = document.querySelector('.backstage-modal:not(.hidden), .presentation-modal:not(.hidden), .office-overlay.open');
  if (hasOpenModal) {
    if (currentMode === 'ppt' && !document.getElementById('pptPresentationModal').classList.contains('hidden')) {
      if (e.key === 'Escape') closeSlideShow();
      else if (e.key === 'ArrowRight' || e.key === ' ') { e.preventDefault(); stepPresentation(1); }
      else if (e.key === 'ArrowLeft') { e.preventDefault(); stepPresentation(-1); }
      else if (e.key.toLowerCase() === 'l') togglePresentationLaser();
      else if (e.key.toLowerCase() === 'n') togglePresentationNotes();
    }
    return;
  }

  if (currentMode === 'excel' && !editingCellInput && !isFormField && !isWordEditor) {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z' && !e.shiftKey) {
      e.preventDefault();
      handleUndo();
    } else if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'y' || (e.key.toLowerCase() === 'z' && e.shiftKey))) {
      e.preventDefault();
      handleRedo();
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c') {
      e.preventDefault();
      copyExcelCell();
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'x') {
      e.preventDefault();
      cutExcelCell();
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'v') {
      e.preventDefault();
      pasteExcelCell();
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'b') {
      e.preventDefault();
      formatSelectedExcelCells('bold');
    } else if (e.key === 'ArrowDown') {
      e.preventDefault();
      selectExcelCell(selectedRow + 1, selectedCol);
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      selectExcelCell(selectedRow - 1, selectedCol);
    } else if (e.key === 'ArrowRight' || e.key === 'Tab') {
      e.preventDefault();
      selectExcelCell(selectedRow, selectedCol + (e.shiftKey ? -1 : 1));
    } else if (e.key === 'ArrowLeft') {
      e.preventDefault();
      selectExcelCell(selectedRow, selectedCol - 1);
    } else if (e.key === 'Enter' || e.key === 'F2') {
      e.preventDefault();
      const td = document.querySelector(`td.excel-cell[data-r="${selectedRow}"][data-c="${selectedCol}"]`);
      if (td) openInlineCellEditor(td, selectedRow, selectedCol);
    } else if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      setCellRawValue(selectedRow, selectedCol, '', true);
    } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      const td = document.querySelector(`td.excel-cell[data-r="${selectedRow}"][data-c="${selectedCol}"]`);
      if (td) {
        e.preventDefault();
        openInlineCellEditor(td, selectedRow, selectedCol, e.key);
      }
    }
  } else if (currentMode === 'ppt') {
    const editingPptText = activeEl && activeEl.isContentEditable;
    if (e.key === 'F5') {
      e.preventDefault();
      startSlideShow();
      return;
    }
    if (e.key === 'Escape') {
      const modal = document.getElementById('pptPresentationModal');
      if (!modal.classList.contains('hidden')) closeSlideShow();
      return;
    }
    if (!document.getElementById('pptPresentationModal').classList.contains('hidden')) {
      if (e.key === 'ArrowRight' || e.key === ' ') stepPresentation(1);
      if (e.key === 'ArrowLeft') stepPresentation(-1);
      return;
    }
    if (!isFormField && !editingPptText) {
      const k = e.key.toLowerCase();
      if ((e.ctrlKey || e.metaKey) && k === 'z' && !e.shiftKey) { e.preventDefault(); undoPpt(); }
      else if ((e.ctrlKey || e.metaKey) && (k === 'y' || (k === 'z' && e.shiftKey))) { e.preventDefault(); redoPpt(); }
      else if ((e.ctrlKey || e.metaKey) && k === 'c') { e.preventDefault(); copyPptElement(); }
      else if ((e.ctrlKey || e.metaKey) && k === 'x') { e.preventDefault(); cutPptElement(); }
      else if ((e.ctrlKey || e.metaKey) && k === 'v') { e.preventDefault(); pastePptElement(); }
      else if ((e.ctrlKey || e.metaKey) && k === 'd') { e.preventDefault(); duplicateSelectedPptElement(); }
      else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); deleteSelectedPptElement(); }
      else if (selectedElementId && ['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key)) {
        e.preventDefault();
        const step = e.shiftKey ? 10 : 2;
        const slide = pptDeck[currentSlideIndex];
        const el = slide?.elements.find((it) => it.id === selectedElementId);
        if (el) {
          pushPptUndo();
          if (e.key === 'ArrowLeft') el.x -= step;
          if (e.key === 'ArrowRight') el.x += step;
          if (e.key === 'ArrowUp') el.y -= step;
          if (e.key === 'ArrowDown') el.y += step;
          savePptState();
          renderCurrentSlideStage();
          renderPptInspector();
        }
      }
    }
  }
}

/* ---- Excel Import & Export (.xlsx / .csv) ---- */
async function importExcelFile(file) {
  if (typeof XLSX === 'undefined') {
    showToast('엑셀 파서를 로드 중입니다. 1초 후 다시 시도해 주세요.');
    return;
  }
  const buffer = await file.arrayBuffer();
  const isXlsx = /\.xlsx?m?$/i.test(file.name) && !/\.xls$/i.test(file.name);
  let stylePkg = null;
  if (isXlsx && typeof JSZip !== 'undefined' && window.XlsxStyleEngine) {
    stylePkg = await window.XlsxStyleEngine.extractStylesFromXlsx(buffer);
  }
  const wb = XLSX.read(buffer, { type: 'array', cellFormula: true, cellNF: true });

  if (window.ExcelUndoManager && !window.ExcelUndoManager.isBatching) window.ExcelUndoManager.pushSnapshot();
  let styledSheetsCount = 0;
  excelSheets = wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name];
    const styleMeta = stylePkg?.sheetMetaMap?.[name] || null;
    if (styleMeta) styledSheetsCount++;

    const range = XLSX.utils.decode_range(ws['!ref'] || 'A1:A1');
    let maxR = range.e.r;
    let maxC = range.e.c;
    if (styleMeta) {
      if (styleMeta.maxRow > maxR) maxR = styleMeta.maxRow;
      if (styleMeta.maxCol > maxC) maxC = styleMeta.maxCol;
      (styleMeta.merges || []).forEach((m) => {
        if (m.r2 > maxR) maxR = m.r2;
        if (m.c2 > maxC) maxC = m.c2;
      });
    }
    const rows = Math.max(40, maxR + 12);
    const cols = Math.max(15, maxC + 4);
    const sheet = createBlankExcelSheet(name, rows, cols);
    sheet.merges = styleMeta?.merges || [];
    sheet.colWidths = styleMeta?.colWidths || {};
    sheet.rowHeights = styleMeta?.rowHeights || {};

    // First populate styled empty/non-empty cell shells from OOXML
    if (styleMeta && styleMeta.cellStyles) {
      Object.keys(styleMeta.cellStyles).forEach((k) => {
        sheet.cells[k] = Object.assign({ raw: '', comma: true }, styleMeta.cellStyles[k]);
      });
    }

    // Then overlay values, formulas & cached formula results from SheetJS
    for (let R = range.s.r; R <= range.e.r; ++R) {
      for (let C = range.s.c; C <= range.e.c; ++C) {
        const addr = XLSX.utils.encode_cell({ r: R, c: C });
        const cell = ws[addr];
        if (!cell) continue;
        const rawVal = cell.f ? `=${cell.f}` : (cell.v !== undefined ? String(cell.v) : '');
        const key = `${R},${C}`;
        if (!sheet.cells[key]) {
          sheet.cells[key] = styleMeta
            ? { raw: '', comma: true }
            : { raw: '', bold: R === 0, bg: R === 0 ? '#f3f2f1' : '', comma: true };
        }
        if (rawVal !== '') {
          sheet.cells[key].raw = rawVal;
          if (cell.f && cell.v !== undefined && cell.v !== null && cell.v !== '') {
            sheet.cells[key].cachedVal = cell.v;
          }
        }
        if (cell.z && cell.z !== 'General' && !sheet.cells[key].numFmtCode) {
          sheet.cells[key].numFmtCode = String(cell.z);
        }
      }
    }
    return sheet;
  });

  const cleanTitle = file.name.replace(/\.[^.]+$/, '');
  const titleEl = document.getElementById('docTitleInput');
  if (titleEl && cleanTitle) titleEl.value = cleanTitle;

  activeSheetIdx = 0;
  selectedRow = 0;
  selectedCol = 0;
  invalidateHyperFormulaCache();
  saveExcelState();
  renderExcelWorkspace();
  const suffix = styledSheetsCount > 0 ? ' · 서식 포함' : '';
  showToast(`'${file.name}' (${excelSheets.length}개 시트${suffix}) 열기 완료!`);
}

function buildWorkbookFromState() {
  const wb = XLSX.utils.book_new();

  excelSheets.forEach((sheet, idx) => {
    let maxR = 0;
    let maxC = 0;
    Object.keys(sheet.cells).forEach((k) => {
      const cell = sheet.cells[k];
      if (cell && cell.raw !== '') {
        const [r, c] = k.split(',').map(Number);
        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;
      }
    });

    const aoa = [];
    for (let r = 0; r <= maxR; r++) {
      const rowArr = [];
      for (let c = 0; c <= maxC; c++) {
        rowArr.push(evaluateCellValue(sheet, r, c));
      }
      aoa.push(rowArr);
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);

    for (let r = 0; r <= maxR; r++) {
      for (let c = 0; c <= maxC; c++) {
        const cell = getCellObj(sheet, r, c);
        if (cell && String(cell.raw).startsWith('=')) {
          const addr = XLSX.utils.encode_cell({ r, c });
          const evaluated = evaluateCellValue(sheet, r, c);
          ws[addr] = {
            t: typeof evaluated === 'number' ? 'n' : 's',
            v: evaluated,
            f: String(cell.raw).slice(1)
          };
        }
      }
    }

    XLSX.utils.book_append_sheet(wb, ws, sheet.name || `Sheet${idx + 1}`);
  });

  return wb;
}

async function exportExcelXLSX() {
  const fileName = `${getCleanDocTitle()}.xlsx`;
  if (window.OfficeHubAPI && typeof window.OfficeHubAPI.getToken === 'function' && window.OfficeHubAPI.getToken()) {
    try {
      const res = await window.OfficeHubAPI.apiFetch('/api/office/export-xlsx', {
        method: 'POST',
        body: JSON.stringify({ title: getCleanDocTitle(), excel_sheets: excelSheets }),
      });
      if (res.ok) {
        const blob = await res.blob();
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = fileName;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
        showToast(`'${fileName}' (서식 포함) 저장 완료!`);
        return;
      }
    } catch (err) {
      console.warn('[NewtOffice] styled export fallback to SheetJS:', err);
    }
  }
  if (typeof XLSX === 'undefined') {
    exportExcelCSV();
    return;
  }
  const wb = buildWorkbookFromState();
  XLSX.writeFile(wb, fileName);
  showToast(`'${fileName}' 저장 완료!`);
}

function exportExcelCSV() {
  const sheet = getActiveSheet();
  let maxR = 0;
  let maxC = 0;
  Object.keys(sheet.cells).forEach((k) => {
    if (sheet.cells[k]?.raw !== '') {
      const [r, c] = k.split(',').map(Number);
      if (r > maxR) maxR = r;
      if (c > maxC) maxC = c;
    }
  });

  const lines = [];
  for (let r = 0; r <= maxR; r++) {
    const rowCols = [];
    for (let c = 0; c <= maxC; c++) {
      const val = String(evaluateCellValue(sheet, r, c) ?? '').replace(/"/g, '""');
      rowCols.push(`"${val}"`);
    }
    lines.push(rowCols.join(','));
  }

  const blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
  triggerBlobDownload(blob, `${getCleanDocTitle()}.csv`);
  showToast('CSV 파일 다운로드 완료!');
}

/* ==================== GLOBAL FILE OPEN ==================== */
async function openOfficeFile(file) {
  if (!file) return;

  const ext = file.name.split('.').pop().toLowerCase();
  const baseName = file.name.replace(/\.[^/.]+$/, '');
  document.getElementById('docTitleInput').value = baseName;
  try {
    localStorage.setItem(STORAGE_KEYS.TITLE, baseName);
  } catch (_) {}

  try {
    if (['xlsx', 'xls', 'csv'].includes(ext)) {
      switchOfficeMode('excel');
      await importExcelFile(file);
    } else if (['docx'].includes(ext)) {
      switchOfficeMode('word');
      await importDocxFile(file);
    } else if (['doc', 'html', 'htm', 'txt'].includes(ext)) {
      const text = await file.text();
      if (['html', 'htm'].includes(ext) && text.includes('newtslides-deck-data') && window.NewtHtmlSlides) {
        switchOfficeMode('slides');
        if (window.NewtHtmlSlides.importHtmlString(text, baseName)) return;
      }
      switchOfficeMode('word');
      const editor = document.getElementById('wordPageEditor');
      if (ext === 'txt') {
        editor.innerHTML = text
          .split(/\r?\n/)
          .map((line) => `<p>${escapeHtml(line) || '&nbsp;'}</p>`)
          .join('');
      } else {
        const parsed = new DOMParser().parseFromString(text, 'text/html');
        if (parsed && parsed.body) {
          parsed.body.querySelectorAll('script, style, link, meta, title, iframe, object').forEach((n) => n.remove());
          editor.innerHTML = parsed.body.innerHTML.trim() ? parsed.body.innerHTML : '<p class="docx-p">(빈 문서)</p>';
        } else {
          editor.innerHTML = '<p class="docx-p">(빈 문서)</p>';
        }
      }
      if (workspaceZoom !== 100) setWorkspaceZoom(100);
      const sc = document.getElementById('wordScrollContainer');
      if (sc) {
        sc.scrollTop = 0;
        sc.scrollLeft = 0;
      }
      saveWordState();
      updateWordCounters();
      showToast(`'${file.name}' 문서를 열었습니다.`);
    } else if (['pptx'].includes(ext)) {
      switchOfficeMode('ppt');
      await importPptxFile(file);
    } else if (ext === 'pdf' && window.NewtPdfStudio) {
      switchOfficeMode('pdf');
      await window.NewtPdfStudio.loadPdfFile(file);
    } else if (ext === 'json' && window.NewtDraftPlanner) {
      const raw = await file.text();
      window.NewtDraftPlanner.importJsonText(raw);
    }
  } catch (err) {
    console.error(err);
    showToast('파일 열기 오류: ' + err.message);
  }
}
window.openOfficeFile = openOfficeFile;

async function handleGlobalFileOpen(event) {
  const file = event.target.files[0];
  if (!file) return;
  event.target.value = '';
  await openOfficeFile(file);
}

/* ============================================================================
 * 2. MS WORD ENGINE
 * ============================================================================ */
function initWordEngine() {
  const editor = document.getElementById('wordPageEditor');
  const scrollEl = document.getElementById('wordScrollContainer');
  const savedHtml = localStorage.getItem(STORAGE_KEYS.WORD_HTML);

  if (savedHtml) {
    editor.innerHTML = savedHtml;
  } else {
    loadWordTemplate('report', true);
  }

  editor.addEventListener('input', () => {
    saveWordState();
    updateWordCounters();
  });

  if (scrollEl) {
    let wordScrollRaf = 0;
    scrollEl.addEventListener('scroll', () => {
      if (wordScrollRaf) return;
      wordScrollRaf = requestAnimationFrame(() => {
        wordScrollRaf = 0;
        if (currentMode === 'word') updateWordPageGuides();
      });
    }, { passive: true });
  }

  if (typeof ResizeObserver !== 'undefined' && editor) {
    let guideRaf = 0;
    let lastW = editor.clientWidth;
    new ResizeObserver(() => {
      if (isLayoutingWordPages || guideRaf) return;
      if (Math.abs(editor.clientWidth - lastW) < 2) return;
      lastW = editor.clientWidth;
      guideRaf = requestAnimationFrame(() => {
        guideRaf = 0;
        updateWordPageGuides();
      });
    }).observe(editor);
  }
  window.addEventListener('resize', () => {
    if (currentMode === 'word') updateWordPageGuides();
  });
  requestAnimationFrame(() => updateWordPageGuides());
}

let isLayoutingWordPages = false;

function getCleanWordHtml() {
  const editor = document.getElementById('wordPageEditor');
  if (!editor) return '';
  const clone = editor.cloneNode(true);
  clone.querySelectorAll('[data-page-push]').forEach((el) => {
    const orig = el.dataset.origMt || '';
    if (orig) el.style.marginTop = orig;
    else el.style.removeProperty('margin-top');
    el.removeAttribute('data-page-push');
    el.removeAttribute('data-orig-mt');
  });
  clone.querySelectorAll('[data-page-break-pad]').forEach((el) => {
    const orig = el.dataset.origMb || '';
    if (orig) el.style.marginBottom = orig;
    else el.style.removeProperty('margin-bottom');
    el.removeAttribute('data-page-break-pad');
    el.removeAttribute('data-orig-mb');
  });
  return clone.innerHTML;
}
window.getCleanWordHtml = getCleanWordHtml;

function getWordPageHeightPx() {
  const editor = document.getElementById('wordPageEditor');
  const isLandscape = editor?.dataset.orientation === 'landscape';
  if (window.innerWidth <= 768 && editor) {
    const w = Math.max(260, editor.clientWidth || 360);
    return Math.max(460, Math.round(w * (isLandscape ? 0.7071 : 1.4142)));
  }
  return isLandscape ? 793.7 : 1122.5;
}

function updateWordPageGuides() {
  if (isLayoutingWordPages) return;
  const editor = document.getElementById('wordPageEditor');
  const guides = document.getElementById('wordPageGuides');
  const scrollEl = document.getElementById('wordScrollContainer');
  if (!editor || !guides) return;

  isLayoutingWordPages = true;
  try {
    const isMobile = window.innerWidth <= 768;
    const pageH = getWordPageHeightPx();
    const gapH = isMobile ? 18 : 26;
    const stride = pageH + gapH;
    const cs = getComputedStyle(editor);
    const rawPad = parseFloat(cs.paddingTop) || (isMobile ? 28 : 83);
    const marginV = isMobile
      ? Math.max(24, Math.min(48, rawPad))
      : Math.max(52, Math.min(130, rawPad));
    const usableH = Math.max(180, pageH - 2 * marginV);

    // 1. Clear previous transient pagination pushes
    editor.querySelectorAll('[data-page-push]').forEach((el) => {
      const orig = el.dataset.origMt || '';
      if (orig) el.style.marginTop = orig;
      else el.style.removeProperty('margin-top');
      delete el.dataset.pagePush;
      delete el.dataset.origMt;
    });
    editor.querySelectorAll('[data-page-break-pad]').forEach((el) => {
      const orig = el.dataset.origMb || '';
      if (orig) el.style.marginBottom = orig;
      else el.style.removeProperty('margin-bottom');
      delete el.dataset.pageBreakPad;
      delete el.dataset.origMb;
    });
    editor.style.minHeight = '';

    // 2. Walk direct element children and push elements past bottom margin + gap + next top margin
    let currentPage = 0;
    const children = Array.from(editor.children);
    let maxBottom = marginV;

    for (let i = 0; i < children.length; i++) {
      const el = children[i];
      if (!(el instanceof HTMLElement)) continue;
      if (el.offsetHeight === 0 && !el.classList.contains('word-manual-page-break')) continue;

      const top = el.offsetTop;
      const h = el.offsetHeight;
      const bot = top + h;
      let p = Math.max(currentPage, Math.floor(top / stride));
      let pageContentTop = p * stride + marginV;
      let pageContentBottom = p * stride + pageH - marginV;

      // Ensure element never sits inside the top margin band of page p
      if (top < pageContentTop && p > 0) {
        const pushPx = Math.ceil(pageContentTop - top);
        if (pushPx > 0) {
          el.dataset.origMt = el.style.marginTop || '';
          el.dataset.pagePush = '1';
          const curMt = parseFloat(getComputedStyle(el).marginTop) || 0;
          el.style.marginTop = `${curMt + pushPx}px`;
        }
      }

      if (el.classList.contains('word-manual-page-break')) {
        const nextPageTop = (p + 1) * stride + marginV;
        const padPx = Math.ceil(nextPageTop - (el.offsetTop + el.offsetHeight));
        if (padPx > 0) {
          el.dataset.origMb = el.style.marginBottom || '';
          el.dataset.pageBreakPad = '1';
          const curMb = parseFloat(getComputedStyle(el).marginBottom) || 0;
          el.style.marginBottom = `${curMb + padPx}px`;
        }
        currentPage = p + 1;
        maxBottom = Math.max(maxBottom, nextPageTop);
        continue;
      }

      // Check updated position against page bottom margin
      const curTop = el.offsetTop;
      const curBot = curTop + el.offsetHeight;
      p = Math.max(currentPage, Math.floor(curTop / stride));
      pageContentTop = p * stride + marginV;
      pageContentBottom = p * stride + pageH - marginV;

      if (curBot > pageContentBottom) {
        // Push whole block/table onto next page if it fits on one page,
        // or if it starts past 25% down the current page (prevents huge orphaned bottom clipping)
        if (el.offsetHeight <= usableH || (curTop - pageContentTop) > usableH * 0.25) {
          const targetTop = (p + 1) * stride + marginV;
          const pushPx = Math.ceil(targetTop - curTop);
          if (pushPx > 0) {
            const existingOrig = el.dataset.pagePush === '1' ? el.dataset.origMt : (el.style.marginTop || '');
            el.dataset.origMt = existingOrig || '';
            el.dataset.pagePush = '1';
            const curMt = parseFloat(getComputedStyle(el).marginTop) || 0;
            el.style.marginTop = `${curMt + pushPx}px`;
            currentPage = p + 1;
          }
        }
      }

      maxBottom = Math.max(maxBottom, el.offsetTop + el.offsetHeight);
    }

    const totalPages = Math.max(1, Math.ceil((maxBottom + marginV + gapH - 4) / stride));
    const finalHeight = Math.round(totalPages * stride - gapH);
    editor.style.minHeight = `${finalHeight}px`;

    // 3. Render desk-colored separator bands between A4 pages (top-aligned, zero overlap with margins)
    let html = '';
    for (let p = 0; p < totalPages - 1; p++) {
      const gapTop = Math.round(p * stride + pageH);
      html += `<div class="word-page-gap" style="top:${gapTop}px;height:${gapH}px;"><span class="word-page-gap-pill">페이지 ${p + 2} / ${totalPages}</span></div>`;
    }
    const sig = `${totalPages}:${Math.round(pageH)}:${gapH}:${Math.round(marginV)}`;
    if (guides.dataset.sig !== sig) {
      guides.innerHTML = html;
      guides.dataset.sig = sig;
    }

    if (currentMode === 'word') {
      const scale = Math.max(0.4, (workspaceZoom || 100) / 100);
      const curPage = scrollEl
        ? Math.min(totalPages, Math.max(1, Math.floor(((scrollEl.scrollTop / scale) + pageH * 0.3) / stride) + 1))
        : 1;
      const ready = document.getElementById('statusReadyText');
      if (ready) ready.textContent = `페이지 ${curPage} / ${totalPages}`;
    }
  } finally {
    requestAnimationFrame(() => { isLayoutingWordPages = false; });
  }
}

function saveWordState() {
  try {
    localStorage.setItem(STORAGE_KEYS.WORD_HTML, getCleanWordHtml());
  } catch (err) {
    console.warn('Word localStorage quota exceeded:', err);
  }
  markAutoSaved();
  window.dispatchEvent(new CustomEvent('newoffice:dirty', { detail: { mode: 'word' } }));
}

function updateWordCounters() {
  const editor = document.getElementById('wordPageEditor');
  if (!editor) return;
  const text = editor.innerText || '';
  const totalChars = text.replace(/\n/g, '').length;
  const noSpaceChars = text.replace(/\s+/g, '').length;
  const words = text.trim() ? text.trim().split(/\s+/).length : 0;

  if (currentMode === 'word') {
    updateWordPageGuides();
    document.getElementById('statusContextInfo').textContent = '한국어 (대한민국)';
    document.getElementById('statusMetricsText').innerHTML =
      `단어: ${words.toLocaleString()}개 &nbsp;&nbsp;&nbsp; 글자 수: ${totalChars.toLocaleString()}자 (공백 제외 ${noSpaceChars.toLocaleString()}자)`;
  }
}

function alertWordCountReport() {
  const editor = document.getElementById('wordPageEditor');
  const text = editor.innerText || '';
  const totalChars = text.replace(/\n/g, '').length;
  const noSpaceChars = text.replace(/\s+/g, '').length;
  const words = text.trim() ? text.trim().split(/\s+/).length : 0;
  alert(`[Word 단어 수 통계]\n\n• 단어 수: ${words.toLocaleString()}개\n• 문자 수(공백 포함): ${totalChars.toLocaleString()}자\n• 문자 수(공백 제외): ${noSpaceChars.toLocaleString()}자`);
}

function execWordCmd(cmd, value = null) {
  document.getElementById('wordPageEditor').focus();
  document.execCommand(cmd, false, value);
  saveWordState();
  updateWordCounters();
}

function applyWordFontSize(sizePt) {
  document.execCommand('fontSize', false, '7');
  const fontElements = document.getElementById('wordPageEditor').querySelectorAll('font[size="7"]');
  fontElements.forEach((el) => {
    el.removeAttribute('size');
    el.style.fontSize = sizePt;
  });
  saveWordState();
}

function setWordPageMargin(mode) {
  const page = document.getElementById('wordPageEditor');
  if (mode === 'narrow') {
    page.style.padding = '12.7mm 12.7mm';
    showToast('좁은 여백(12.7mm)이 적용되었습니다.');
  } else if (mode === 'wide') {
    page.style.padding = '30mm 28mm';
    showToast('넓은 여백(30mm)이 적용되었습니다.');
  } else {
    page.style.padding = '22mm 20mm';
    showToast('보통 여백(22mm)이 적용되었습니다.');
  }
  updateWordPageGuides();
}

function setWordPageOrientation(mode) {
  const page = document.getElementById('wordPageEditor');
  page.dataset.orientation = mode === 'landscape' ? 'landscape' : 'portrait';
  if (mode === 'landscape') {
    page.style.width = '297mm';
    page.style.minHeight = '210mm';
    showToast('가로 용지 방향으로 전환되었습니다.');
  } else {
    page.style.width = '210mm';
    page.style.minHeight = '297mm';
    showToast('세로 용지 방향으로 전환되었습니다.');
  }
  updateWordPageGuides();
}

function nudgeWordFontSize(deltaPt) {
  const sel = document.getElementById('wordFontSize');
  const cur = parseFloat(sel?.value || '11') || 11;
  const next = Math.max(8, Math.min(48, cur + deltaPt));
  if (sel) sel.value = `${next}pt`;
  applyWordFontSize(`${next}pt`);
}

function setWordLineHeight(lh) {
  const page = document.getElementById('wordPageEditor');
  if (!page) return;
  page.style.lineHeight = String(lh);
  saveWordState();
  updateWordPageGuides();
  showToast(`줄 간격 ${lh} 적용`);
}

function insertWordBlockquote() {
  execWordCmd('insertHTML', '<blockquote>인용할 문장을 입력하세요.</blockquote><p><br></p>');
}

function insertWordPageBreak() {
  const ed = document.getElementById('wordPageEditor');
  if (!ed) return;
  const breakHtml = '<div class="word-manual-page-break" contenteditable="false" style="page-break-before:always;break-before:page;"><span>페이지 나누기</span></div><p><br></p>';
  const sel = window.getSelection();
  if (sel && sel.rangeCount > 0 && ed.contains(sel.anchorNode)) {
    document.execCommand('insertHTML', false, breakHtml);
  } else {
    ed.insertAdjacentHTML('beforeend', breakHtml);
  }
  saveWordState();
  updateWordPageGuides();
  showToast('페이지 나누기가 삽입되었습니다.');
}

function insertWordCoverPage() {
  const ed = document.getElementById('wordPageEditor');
  if (!ed) return;
  const today = new Date().toISOString().slice(0, 10);
  const title = getCleanDocTitle();
  const coverHtml = `
    <div style="text-align:center;padding:60px 20px 80px;">
      <p style="font-size:11pt;letter-spacing:0.25em;color:#2b579a;font-weight:700;margin-bottom:24px;">DOCUMENT REPORT</p>
      <h1 style="font-size:28pt;color:#0f172a;border:none;margin:0 0 18px;">${escapeHtml(title)}</h1>
      <p style="font-size:13pt;color:#475569;margin-bottom:60px;">부제 또는 문서 개요를 입력하세요</p>
      <hr style="width:80px;border:none;border-top:3px solid #2b579a;margin:0 auto 40px;" />
      <p style="font-size:11pt;color:#334155;">작성일: ${today}</p>
      <p style="font-size:11pt;color:#334155;">작성자 / 부서: 담당자 입력</p>
    </div>
    <div class="word-manual-page-break" contenteditable="false" style="page-break-before:always;break-before:page;"><span>페이지 나누기</span></div>
  `;
  ed.innerHTML = coverHtml + ed.innerHTML;
  saveWordState();
  updateWordPageGuides();
  showToast('문서 표지가 맨 앞에 삽입되었습니다.');
}

function insertWordToc() {
  const ed = document.getElementById('wordPageEditor');
  if (!ed) return;
  const headings = Array.from(ed.querySelectorAll('h1, h2, h3'));
  if (!headings.length) {
    showToast('문서에 제목(H1~H3)이 없어 목차를 생성할 수 없습니다.');
    return;
  }
  const items = headings.map((h) => {
    const level = parseInt(h.tagName[1], 10);
    const pad = (level - 1) * 18;
    return `<div class="word-toc-item" style="padding-left:${pad}px;">${level === 1 ? '• ' : '- '}${escapeHtml(h.innerText.trim())}</div>`;
  }).join('');
  const tocHtml = `<div class="word-toc-box" contenteditable="false"><h3>목차 (Table of Contents)</h3>${items}</div><p><br></p>`;
  ed.insertAdjacentHTML('afterbegin', tocHtml);
  saveWordState();
  updateWordPageGuides();
  showToast(`목차가 자동 생성되었습니다 (${headings.length}개 항목).`);
}

function insertWordTableRow() {
  const sel = window.getSelection();
  let node = sel?.anchorNode;
  while (node && node.id !== 'wordPageEditor') {
    if (node.tagName === 'TR') {
      const cols = node.children.length || 3;
      const tr = document.createElement('tr');
      for (let i = 0; i < cols; i++) {
        const td = document.createElement('td');
        td.textContent = '내용 입력';
        tr.appendChild(td);
      }
      node.parentNode.insertBefore(tr, node.nextSibling);
      saveWordState();
      updateWordPageGuides();
      showToast('표에 새 행이 추가되었습니다.');
      return;
    }
    node = node.parentNode;
  }
  showToast('행을 추가할 표 안의 셀에 커서를 놓아주세요.');
}

function insertWordTableCol() {
  const sel = window.getSelection();
  let node = sel?.anchorNode;
  while (node && node.id !== 'wordPageEditor') {
    if (node.tagName === 'TABLE') {
      Array.from(node.rows).forEach((row, rIdx) => {
        const cell = document.createElement(rIdx === 0 && row.querySelector('th') ? 'th' : 'td');
        cell.textContent = rIdx === 0 ? '새 항목' : '내용';
        row.appendChild(cell);
      });
      saveWordState();
      showToast('표에 새 열이 추가되었습니다.');
      return;
    }
    node = node.parentNode;
  }
  showToast('열을 추가할 표 안의 셀에 커서를 놓아주세요.');
}

function insertWordLink() {
  const url = prompt('삽입할 웹 주소를 입력하세요:', 'https://');
  if (!url || url === 'https://') return;
  const label = prompt('표시할 텍스트:', url) || url;
  execWordCmd('insertHTML', `<a href="${escapeHtml(url)}" target="_blank" rel="noopener" style="color:#2563eb;text-decoration:underline;">${escapeHtml(label)}</a>`);
}

function insertWordDateTime() {
  const now = new Date();
  const str = `${now.getFullYear()}년 ${now.getMonth() + 1}월 ${now.getDate()}일 ${now.toTimeString().slice(0, 5)}`;
  execWordCmd('insertText', str);
}

function insertWordSymbol() {
  const sym = prompt('삽입할 특수 기호를 선택/입력하세요:\n※  ★  ☆  ○  ●  □  ■  △  ▲  →  ↔  ✓  ①  ②  ③  ㈜  ㎡  ℃  ±', '※');
  if (!sym) return;
  execWordCmd('insertText', sym);
}

function insertWordHeaderFooter() {
  const ed = document.getElementById('wordPageEditor');
  if (!ed) return;
  const h = prompt('머리글 텍스트 (비워두면 생략):', getCleanDocTitle());
  if (h !== null && h.trim()) {
    let hdr = ed.querySelector('.word-header-strip');
    if (!hdr) {
      hdr = document.createElement('div');
      hdr.className = 'word-header-strip';
      ed.insertBefore(hdr, ed.firstChild);
    }
    hdr.textContent = h.trim();
  }
  const f = prompt('바닥글 텍스트 (비워두면 생략):', 'NewtOffice Document');
  if (f !== null && f.trim()) {
    let ftr = ed.querySelector('.word-footer-strip');
    if (!ftr) {
      ftr = document.createElement('div');
      ftr.className = 'word-footer-strip';
      ed.appendChild(ftr);
    }
    ftr.textContent = f.trim();
  }
  saveWordState();
  updateWordPageGuides();
}

function setWordPaperSize(size) {
  const page = document.getElementById('wordPageEditor');
  if (!page) return;
  if (size === 'Letter') {
    page.style.width = page.dataset.orientation === 'landscape' ? '279.4mm' : '215.9mm';
    page.style.minHeight = page.dataset.orientation === 'landscape' ? '215.9mm' : '279.4mm';
    showToast('용지 크기: Letter (215.9 × 279.4mm)');
  } else {
    page.style.width = page.dataset.orientation === 'landscape' ? '297mm' : '210mm';
    page.style.minHeight = page.dataset.orientation === 'landscape' ? '210mm' : '297mm';
    showToast('용지 크기: A4 (210 × 297mm)');
  }
  updateWordPageGuides();
}

function setWordColumns(cols) {
  const page = document.getElementById('wordPageEditor');
  if (!page) return;
  if (cols === 2) {
    page.style.columnCount = '2';
    page.style.columnGap = '28px';
    showToast('2단 레이아웃이 적용되었습니다.');
  } else {
    page.style.columnCount = '';
    page.style.columnGap = '';
    showToast('1단 레이아웃으로 전환되었습니다.');
  }
  updateWordPageGuides();
}

function setWordPageBg(hex) {
  const page = document.getElementById('wordPageEditor');
  if (page) page.style.background = hex;
}

function toggleWordWatermark() {
  const page = document.getElementById('wordPageEditor');
  if (!page) return;
  if (page.classList.contains('has-watermark')) {
    page.classList.remove('has-watermark');
    showToast('워터마크가 제거되었습니다.');
    return;
  }
  const txt = prompt('워터마크 문구를 입력하세요:', '대외비');
  if (!txt) return;
  page.dataset.watermark = txt.trim();
  page.classList.add('has-watermark');
  showToast(`워터마크 '${txt.trim()}' 표시`);
}

function toggleWordRuler() {
  const r = document.querySelector('.word-ruler-bar');
  if (!r) return;
  r.style.display = r.style.display === 'none' ? 'flex' : 'none';
}

function insertWordCommentHighlight() {
  const note = prompt('메모 내용을 입력하세요:', '검토 필요');
  if (!note) return;
  const sel = window.getSelection()?.toString() || '강조 문구';
  execWordCmd('insertHTML', `<mark style="background:#fef08a;padding:0 2px;" title="메모: ${escapeHtml(note)}">${escapeHtml(sel)}</mark><sup style="color:#b45309;font-size:9px;margin-left:2px;">[${escapeHtml(note)}]</sup>`);
}

function toggleWordReadOnly() {
  const page = document.getElementById('wordPageEditor');
  const btn = document.getElementById('wordReadOnlyBtn');
  if (!page) return;
  const next = page.contentEditable === 'true' ? 'false' : 'true';
  page.contentEditable = next;
  btn?.classList.toggle('active-toggle', next === 'false');
  showToast(next === 'false' ? '읽기 전용 모드로 전환되었습니다.' : '편집 모드로 전환되었습니다.');
}

function insertWordTable() {
  const rows = parseInt(prompt('표의 행(줄) 수를 입력하세요:', '3'), 10) || 3;
  const cols = parseInt(prompt('표의 열(칸) 수를 입력하세요:', '3'), 10) || 3;

  let html = '<table><thead><tr>';
  for (let c = 0; c < cols; c++) html += `<th>항목 ${c + 1}</th>`;
  html += '</tr></thead><tbody>';
  for (let r = 0; r < rows - 1; r++) {
    html += '<tr>';
    for (let c = 0; c < cols; c++) html += '<td>내용 입력</td>';
    html += '</tr>';
  }
  html += '</tbody></table><p><br></p>';
  execWordCmd('insertHTML', html);
}

function insertWordImage() {
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = 'image/*';
  input.onchange = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      execWordCmd('insertHTML', `<p><img src="${reader.result}" style="max-width:100%; height:auto;" /></p>`);
    };
    reader.readAsDataURL(file);
  };
  input.click();
}

function insertWordHR() {
  execWordCmd('insertHTML', '<hr style="border:none; border-top:1px solid #cbd5e1; margin:16px 0;" /><p><br></p>');
}

function insertWordCalloutBox() {
  const html = `<div style="background:#e8eef7; border-left:4px solid #2b579a; padding:12px 16px; margin:14px 0;"><strong>💡 핵심 요약:</strong> 여기에 강조할 내용을 작성하세요.</div><p><br></p>`;
  execWordCmd('insertHTML', html);
}

function loadWordTemplate(type, silent = false) {
  const editor = document.getElementById('wordPageEditor');
  const today = new Date().toISOString().slice(0, 10);

  if (type === 'report') {
    editor.innerHTML = `
      <h1>2026년 프로젝트 추진 기획 및 업무 보고서</h1>
      <p style="color:#475569;"><strong>작성일자:</strong> ${today} &nbsp;|&nbsp; <strong>작성부서:</strong> 전략기획팀 &nbsp;|&nbsp; <strong>문서등급:</strong> 대외비</p>
      <hr style="border:none; border-top:2px solid #2b579a; margin:14px 0 20px;" />

      <h2>1. 추진 배경 및 목적</h2>
      <p>상용 MS 365 오피스 정기 구독료를 100% 절감하고, 어느 노트북에서나 익숙한 MS 오피스 리본 UI 그대로 엑셀·워드·파워포인트 문서를 편집·저장할 수 있는 환경을 구축합니다.</p>

      <h2>2. 주요 실행 계획 및 비용 비교</h2>
      <table>
        <thead>
          <tr>
            <th>구분</th>
            <th>기존 방식 (MS 365 유료 구독)</th>
            <th>신규 도입 (MS 스타일 웹 오피스)</th>
            <th>절감 효과</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <td><strong>연간 구독료</strong></td>
            <td>매년 정기 결제 발생</td>
            <td><strong>0원 (평생 무료)</strong></td>
            <td>100% 비용 절감</td>
          </tr>
          <tr>
            <td><strong>화면 구성</strong></td>
            <td>MS Office 리본 메뉴</td>
            <td><strong>동일한 MS Office 리본 UI 적용</strong></td>
            <td>적응 시간 0초</td>
          </tr>
          <tr>
            <td><strong>호환 파일</strong></td>
            <td>.xlsx, .docx, .pptx</td>
            <td><strong>.xlsx, .docx/.doc, .pptx 완벽 지원</strong></td>
            <td>100% 호환</td>
          </tr>
        </tbody>
      </table>
    `;
  } else if (type === 'minutes') {
    editor.innerHTML = `
      <h1>주간 실무 회의록</h1>
      <table>
        <tbody>
          <tr>
            <th style="width:20%;">회의 일시</th>
            <td style="width:30%;">${today} 10:00 ~ 11:00</td>
            <th style="width:20%;">회의 장소</th>
            <td style="width:30%;">대회의실</td>
          </tr>
          <tr>
            <th>참석자</th>
            <td colspan="3">홍길동 팀장, 김철수 선임, 이영희 매니저</td>
          </tr>
          <tr>
            <th>회의 안건</th>
            <td colspan="3"><strong>신규 사업 마일스톤 점검 및 리소스 배분</strong></td>
          </tr>
        </tbody>
      </table>
      <h2>1. 주요 결정 사항</h2>
      <ul>
        <li>핵심 과제 A: 금주 금요일까지 예산안 엑셀 시트 확정</li>
        <li>핵심 과제 B: 차주 화요일 고객사 제안 PPT 발표 진행</li>
      </ul>
    `;
  } else if (type === 'contract') {
    editor.innerHTML = `
      <h1 style="text-align:center;">업무 협약 및 표준 합의서</h1>
      <p style="text-align:center; color:#64748b;">문서번호: 제 2026-001 호</p>
      <p><br></p>
      <p><strong>갑 (발주자):</strong> ________________________ (인)</p>
      <p><strong>을 (수행자):</strong> ________________________ (인)</p>
      <h2>제 1 조 (목적)</h2>
      <p>본 합의서는 '갑'과 '을' 간의 프로젝트 수행 범위 및 상호 권리·의무를 규정함을 목적으로 한다.</p>
      <h2>제 2 조 (계약 기간 및 금액)</h2>
      <ul>
        <li><strong>계약 기간:</strong> ${today} ~ 2026-12-31</li>
        <li><strong>계약 금액:</strong> 일금 __________________ 원정 (₩ ____________)</li>
      </ul>
    `;
  }

  saveWordState();
  updateWordCounters();
  if (!silent) showToast('Word 문서 서식이 적용되었습니다.');
}

async function importDocxFile(file) {
  const arrayBuffer = await file.arrayBuffer();
  const baseName = (file.name || '').replace(/\.[^/.]+$/, '');
  const titleInput = document.getElementById('docTitleInput');
  if (titleInput && baseName) {
    titleInput.value = baseName;
    try {
      localStorage.setItem(STORAGE_KEYS.TITLE, baseName);
    } catch (_) {}
  }

  // Wait briefly for deferred JSZip script if still loading
  if (typeof JSZip === 'undefined') {
    for (let i = 0; i < 30; i++) {
      await new Promise((r) => setTimeout(r, 50));
      if (typeof JSZip !== 'undefined') break;
    }
  }

  let html = '';
  let usedStyledEngine = false;
  if (typeof JSZip !== 'undefined' && window.DocxStyleEngine && typeof window.DocxStyleEngine.convertDocxToStyledHtml === 'function') {
    try {
      const converted = await window.DocxStyleEngine.convertDocxToStyledHtml(arrayBuffer);
      html = converted && converted.html ? converted.html : '';
      usedStyledEngine = true;
    } catch (err) {
      console.warn('DocxStyleEngine fallback to mammoth:', err);
    }
  }

  if (!usedStyledEngine) {
    if (typeof mammoth === 'undefined') {
      showToast('DOCX 파서를 불러오는 중입니다. 1초 후 다시 시도해 주세요.');
      return;
    }
    const result = await mammoth.convertToHtml({ arrayBuffer });
    html = result.value || '';
  }

  const editor = document.getElementById('wordPageEditor');
  editor.innerHTML = html || '<p class="docx-p">(빈 문서)</p>';
  if (workspaceZoom !== 100) setWorkspaceZoom(100);
  const sc = document.getElementById('wordScrollContainer');
  if (sc) {
    sc.scrollTop = 0;
    sc.scrollLeft = 0;
  }
  saveWordState();
  updateWordCounters();
  showToast(
    usedStyledEngine
      ? `워드 파일 '${file.name}' 열기 완료 (서식 적용)`
      : `워드 파일 '${file.name}' 열기 완료 (기본 모드)`
  );
}

function exportWordDoc() {
  const content = getCleanWordHtml();
  const title = getCleanDocTitle();
  const fullWordHtml = `
    <html xmlns:o='urn:schemas-microsoft-com:office:office'
          xmlns:w='urn:schemas-microsoft-com:office:word'
          xmlns='http://www.w3.org/TR/REC-html40'>
    <head>
      <meta charset='utf-8'>
      <title>${escapeHtml(title)}</title>
      <style>
        @page { size: 21cm 29.7cm; margin: 2cm; }
        body { font-family: 'Malgun Gothic', '맑은 고딕', sans-serif; font-size: 11pt; line-height: 1.65; color: #1e293b; }
        .word-table-scroll { width: 100%; margin: 10px 0; }
        table:not(.docx-tbl) { width: 100%; border-collapse: collapse; margin: 12px 0; }
        table:not(.docx-tbl) th, table:not(.docx-tbl) td { border: 1px solid #64748b; padding: 6px 8px; }
        table:not(.docx-tbl) th { font-weight: bold; }
        table:not(.docx-tbl) tr:not([style*="background"]) > th:not([style*="background"]) { background-color: #f1f5f9; }
        table.docx-tbl { width: 100%; border-collapse: collapse; margin: 10px 0; }
        table.docx-tbl td, table.docx-tbl th { border: none; vertical-align: top; }
        .docx-p { margin: 0 0 6pt 0; }
        .word-manual-page-break { height: 0; margin: 0; border: none; page-break-before: always; break-before: page; }
        .word-manual-page-break span { display: none; }
        .word-toc-box { background: #f8fafc; border: 1px solid #cbd5e1; padding: 10px 14px; margin: 10px 0 14px; }
        blockquote { border-left: 4px solid #2b579a; padding: 8px 12px; color: #334155; background: #f8fafc; }
        .draft-para { margin: 0 0 6pt 0; padding-left: 14pt; text-indent: -14pt; line-height: 1.8; }
        .draft-below-heading { text-align: center; margin: 20pt 0 18pt 0; letter-spacing: 6pt; font-size: 10.5pt; }
        .draft-sublist { margin: 0 0 20pt 8pt; }
        .draft-subitem { margin: 0 0 4pt 0; line-height: 1.75; font-size: 10.5pt; }
        .draft-subitem-key { display: inline; font-weight: normal; margin-right: 4pt; }
        .draft-subitem-val { display: inline; }
        .draft-subitem-detail-line { display: block; margin-left: 14pt; }
        .draft-attachment-line { margin: 14pt 0 0 0; font-size: 10.5pt; }
      </style>
    </head>
    <body>${content}</body>
    </html>
  `;
  const blob = new Blob(['\uFEFF', fullWordHtml], { type: 'application/msword;charset=utf-8' });
  triggerBlobDownload(blob, `${title}.doc`);
  showToast(`'${title}.doc' 저장 완료!`);
}

function printWordDocument() {
  window.print();
}

/* ============================================================================
 * 3. MS POWERPOINT ENGINE
 * ============================================================================ */
function initPptEngine() {
  const saved = localStorage.getItem(STORAGE_KEYS.PPT_DECK);
  if (saved) {
    try {
      pptDeck = JSON.parse(saved);
    } catch (e) {
      pptDeck = null;
    }
  }
  if (!pptDeck || !Array.isArray(pptDeck) || pptDeck.length === 0) {
    loadPptTemplateDeck('pitch', true);
  } else {
    renderPptWorkspace();
  }
}

function createDefaultTitleSlide() {
  return {
    id: 'slide_' + Date.now(),
    bg: '#ffffff',
    notes: '',
    elements: [
      {
        id: 'el_' + Date.now() + '_1',
        type: 'text',
        x: 70,
        y: 160,
        w: 820,
        h: 90,
        text: '제목을 추가하려면 클릭하세요',
        fontSize: 42,
        color: '#0f172a',
        bg: 'transparent',
        bold: true,
        align: 'left'
      },
      {
        id: 'el_' + Date.now() + '_2',
        type: 'text',
        x: 70,
        y: 265,
        w: 750,
        h: 60,
        text: '부제목을 추가하려면 클릭하세요',
        fontSize: 20,
        color: '#475569',
        bg: 'transparent',
        bold: false,
        align: 'left'
      }
    ]
  };
}

function loadPptTemplateDeck(templateName, silent = false) {
  if (templateName === 'pitch') {
    pptDeck = [
      {
        id: 's1',
        bg: '#0f172a',
        notes: '표지 슬라이드',
        elements: [
          {
            id: 'e1',
            type: 'box',
            x: 70,
            y: 120,
            w: 170,
            h: 36,
            text: '2026 PRESENTATION',
            fontSize: 13,
            color: '#ffffff',
            bg: '#b7472a',
            bold: true,
            align: 'center'
          },
          {
            id: 'e2',
            type: 'text',
            x: 70,
            y: 180,
            w: 820,
            h: 110,
            text: '비즈니스 전략 및 도입 제안서',
            fontSize: 44,
            color: '#ffffff',
            bg: 'transparent',
            bold: true,
            align: 'left'
          },
          {
            id: 'e3',
            type: 'text',
            x: 70,
            y: 300,
            w: 760,
            h: 70,
            text: '익숙한 MS Office 365 리본 인터페이스 기반 초경량 웹 오피스',
            fontSize: 20,
            color: '#94a3b8',
            bg: 'transparent',
            bold: false,
            align: 'left'
          }
        ]
      },
      {
        id: 's2',
        bg: '#ffffff',
        notes: '핵심 장점 3가지',
        elements: [
          {
            id: 'e21',
            type: 'text',
            x: 60,
            y: 45,
            w: 840,
            h: 55,
            text: '1. 핵심 도입 효과 (Key Benefits)',
            fontSize: 30,
            color: '#0f172a',
            bg: 'transparent',
            bold: true,
            align: 'left'
          },
          {
            id: 'e22',
            type: 'box',
            x: 60,
            y: 140,
            w: 260,
            h: 300,
            text: '💰 구독료 0원\n\n매년 나가는 MS 365 정기 결제 비용을 100% 절감합니다.',
            fontSize: 18,
            color: '#1e293b',
            bg: '#f1f5f9',
            bold: false,
            align: 'left'
          },
          {
            id: 'e23',
            type: 'box',
            x: 350,
            y: 140,
            w: 260,
            h: 300,
            text: '⚡ 익숙한 리본 UI\n\n실제 MS 오피스와 동일한 홈/삽입/수식 리본 메뉴를 제공합니다.',
            fontSize: 18,
            color: '#1e293b',
            bg: '#eff6ff',
            bold: false,
            align: 'left'
          },
          {
            id: 'e24',
            type: 'box',
            x: 640,
            y: 140,
            w: 260,
            h: 300,
            text: '📂 완벽한 파일 호환\n\n.xlsx, .docx, .pptx 파일을 그대로 열고 저장합니다.',
            fontSize: 18,
            color: '#1e293b',
            bg: '#ecfdf5',
            bold: false,
            align: 'left'
          }
        ]
      },
      {
        id: 's3',
        bg: '#f8fafc',
        notes: '지원 기능 요약 표',
        elements: [
          {
            id: 'e31',
            type: 'text',
            x: 60,
            y: 45,
            w: 840,
            h: 55,
            text: '2. 기능 및 포맷 지원 현황',
            fontSize: 30,
            color: '#0f172a',
            bg: 'transparent',
            bold: true,
            align: 'left'
          },
          {
            id: 'e32',
            type: 'table',
            x: 60,
            y: 135,
            w: 840,
            h: 260,
            rows: [
              ['오피스 모듈', '지원 기능', '출력 파일 포맷'],
              ['Excel', '수식 계산(SUM/AVERAGE), 다중 시트, 셀 서식', '표준 .xlsx / .csv'],
              ['Word', 'A4 페이지 편집, 눈금자, 표/이미지 삽입', 'MS 호환 .doc / PDF'],
              ['PowerPoint', '16:9 슬라이드 편집, 발표 모드(F5)', '표준 PowerPoint .pptx']
            ],
            fontSize: 16,
            color: '#0f172a',
            bg: '#ffffff'
          }
        ]
      }
    ];
  } else if (templateName === 'weekly') {
    pptDeck = [
      {
        id: 'w1',
        bg: '#eff6ff',
        notes: '',
        elements: [
          {
            id: 'we1',
            type: 'text',
            x: 70,
            y: 190,
            w: 820,
            h: 90,
            text: '주간 업무 실적 및 차주 계획',
            fontSize: 42,
            color: '#1e3a8a',
            bg: 'transparent',
            bold: true,
            align: 'left'
          }
        ]
      },
      {
        id: 'w2',
        bg: '#ffffff',
        notes: '',
        elements: [
          {
            id: 'we21',
            type: 'text',
            x: 60,
            y: 45,
            w: 840,
            h: 55,
            text: '금주 주요 진행 실적',
            fontSize: 30,
            color: '#0f172a',
            bg: 'transparent',
            bold: true,
            align: 'left'
          },
          {
            id: 'we22',
            type: 'box',
            x: 60,
            y: 130,
            w: 840,
            h: 320,
            text: '• 핵심 과제 1: MS 오피스 365 정통 리본 UI 적용 완료\n\n• 핵심 과제 2: 신규 고객사 제안서 작성 완료',
            fontSize: 22,
            color: '#1e293b',
            bg: '#f8fafc',
            bold: false,
            align: 'left'
          }
        ]
      }
    ];
  }

  currentSlideIndex = 0;
  selectedElementId = null;
  savePptState();
  renderPptWorkspace();
  if (!silent) showToast('PowerPoint 템플릿이 적용되었습니다.');
}

function savePptState() {
  localStorage.setItem(STORAGE_KEYS.PPT_DECK, JSON.stringify(pptDeck));
  markAutoSaved();
  window.dispatchEvent(new CustomEvent('newoffice:dirty', { detail: { mode: 'ppt' } }));
}

function pushPptUndo() {
  try {
    pptUndoStack.push(JSON.stringify({ pptDeck, currentSlideIndex, selectedElementId }));
    if (pptUndoStack.length > 40) pptUndoStack.shift();
    pptRedoStack = [];
  } catch (_) {}
}

function undoPpt() {
  if (!pptUndoStack.length) {
    showToast('실행 취소할 PPT 작업이 없습니다.');
    return;
  }
  pptRedoStack.push(JSON.stringify({ pptDeck, currentSlideIndex, selectedElementId }));
  const snap = JSON.parse(pptUndoStack.pop());
  pptDeck = snap.pptDeck;
  currentSlideIndex = Math.max(0, Math.min(pptDeck.length - 1, snap.currentSlideIndex || 0));
  selectedElementId = snap.selectedElementId || null;
  savePptState();
  renderPptWorkspace();
  showToast('실행 취소');
}

function redoPpt() {
  if (!pptRedoStack.length) {
    showToast('다시 실행할 PPT 작업이 없습니다.');
    return;
  }
  pptUndoStack.push(JSON.stringify({ pptDeck, currentSlideIndex, selectedElementId }));
  const snap = JSON.parse(pptRedoStack.pop());
  pptDeck = snap.pptDeck;
  currentSlideIndex = Math.max(0, Math.min(pptDeck.length - 1, snap.currentSlideIndex || 0));
  selectedElementId = snap.selectedElementId || null;
  savePptState();
  renderPptWorkspace();
  showToast('다시 실행');
}

function getPptStageDims() {
  return pptAspectRatio === '4:3' ? { w: 800, h: 600 } : { w: 960, h: 540 };
}

function getEffectivePptScale(stageEl) {
  if (!stageEl) return 1;
  const r = stageEl.getBoundingClientRect();
  const baseW = stageEl.offsetWidth || getPptStageDims().w;
  return baseW > 0 ? Math.max(0.2, r.width / baseW) : 1;
}

function isDarkBgCss(bgCss) {
  const s = String(bgCss || '').toLowerCase();
  if (s.includes('#0f172a') || s.includes('#1e3a8a') || s.includes('#be123c') || s.includes('#065f46') || s.includes('#334155')) return true;
  const m = s.match(/#([0-9a-f]{6})/);
  if (!m) return false;
  const n = parseInt(m[1], 16);
  const lum = (((n >> 16) & 255) * 299 + ((n >> 8) & 255) * 587 + (n & 255) * 114) / 1000;
  return lum < 128;
}

function extractPrimaryHex(bgCss, fallback = 'FFFFFF') {
  const m = String(bgCss || '').match(/#([0-9a-fA-F]{6})/);
  return m ? m[1].toUpperCase() : fallback;
}

function buildPptChartSvg(el) {
  const cd = el.chartData || {
    title: '분기별 실적 (단위: 백만원)',
    labels: ['1Q', '2Q', '3Q', '4Q'],
    values: [42, 68, 55, 92],
    color: '#b7472a'
  };
  const W = Math.max(220, el.w || 460);
  const H = Math.max(140, el.h || 260);
  const padL = 36, padR = 16, padT = 32, padB = 28;
  const plotW = W - padL - padR;
  const plotH = Math.max(40, H - padT - padB);
  const vals = (cd.values || []).map((v) => Math.max(0, Number(v) || 0));
  const maxVal = Math.max(1, ...vals);
  const step = plotW / Math.max(1, vals.length);
  const bw = Math.max(14, step * 0.56);
  const baseCol = cd.color || '#b7472a';
  let bars = '';
  vals.forEach((v, i) => {
    const bh = (v / maxVal) * plotH;
    const x = padL + i * step + (step - bw) / 2;
    const y = padT + plotH - bh;
    const lbl = (cd.labels && cd.labels[i]) || `항목${i + 1}`;
    bars += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" rx="4" fill="${baseCol}" opacity="0.9"/>`;
    bars += `<text x="${(x + bw / 2).toFixed(1)}" y="${Math.max(26, y - 4).toFixed(1)}" font-size="11" font-weight="700" text-anchor="middle" fill="#1e293b">${v}</text>`;
    bars += `<text x="${(x + bw / 2).toFixed(1)}" y="${padT + plotH + 16}" font-size="11" text-anchor="middle" fill="#475569">${escapeHtml(lbl)}</text>`;
  });
  return `<svg viewBox="0 0 ${W} ${H}" width="100%" height="100%" style="display:block;">
    <text x="${W / 2}" y="18" font-size="13" font-weight="700" text-anchor="middle" fill="#0f172a">${escapeHtml(cd.title || '차트')}</text>
    <line x1="${padL}" y1="${padT + plotH}" x2="${padL + plotW}" y2="${padT + plotH}" stroke="#94a3b8"/>
    ${bars}
  </svg>`;
}

function buildPptArrowSvg(el) {
  const fill = el.bg && el.bg !== 'transparent' ? el.bg : '#b7472a';
  const stroke = el.borderColor || 'none';
  const sw = el.borderWidth || 0;
  return `<svg viewBox="0 0 100 60" preserveAspectRatio="none" width="100%" height="100%" style="position:absolute;inset:0;pointer-events:none;">
    <polygon points="0,18 65,18 65,4 100,30 65,56 65,42 0,42" fill="${fill}" stroke="${stroke}" stroke-width="${sw}"/>
  </svg>`;
}

function syncPptRibbonIndicators() {
  const slide = pptDeck[currentSlideIndex];
  const layoutSel = document.getElementById('pptLayoutSelect');
  if (layoutSel && slide?.layout) layoutSel.value = slide.layout;
  const curTrans = slide?.transition || 'none';
  document.querySelectorAll('[data-ppt-trans]').forEach((btn) => {
    btn.classList.toggle('active-toggle', btn.dataset.pptTrans === curTrans);
  });
  document.getElementById('pptSlideNumBtn')?.classList.toggle('active-toggle', pptShowSlideNumbers);
  document.getElementById('pptHideSlideBtn')?.classList.toggle('active-toggle', Boolean(slide?.hidden));
  document.getElementById('pptRatio169Btn')?.classList.toggle('active-toggle', pptAspectRatio === '16:9');
  document.getElementById('pptRatio43Btn')?.classList.toggle('active-toggle', pptAspectRatio === '4:3');
}

function renderPptWorkspace() {
  renderPptThumbnails();
  renderCurrentSlideStage();
  renderPptInspector();
  syncPptRibbonIndicators();

  if (currentMode === 'ppt') {
    document.getElementById('statusReadyText').textContent =
      `슬라이드 ${currentSlideIndex + 1} / ${pptDeck.length}`;
    document.getElementById('statusContextInfo').textContent = '한국어 (대한민국)';
    document.getElementById('statusMetricsText').innerHTML =
      `개체 수: ${pptDeck[currentSlideIndex]?.elements.length || 0}개 &nbsp;&nbsp;&nbsp; ${pptAspectRatio} ${pptAspectRatio === '4:3' ? '표준' : '와이드스크린'}`;
  }
}

function renderPptThumbnails() {
  const listEl = document.getElementById('pptThumbnailList');
  if (!listEl) return;
  listEl.innerHTML = '';

  pptDeck.forEach((slide, idx) => {
    const row = document.createElement('div');
    row.className = `slide-thumb-row ${idx === currentSlideIndex ? 'active' : ''}${slide.hidden ? ' is-hidden-slide' : ''}`;
    row.onclick = () => {
      currentSlideIndex = idx;
      selectedElementId = null;
      renderPptWorkspace();
    };

    const firstText = slide.elements.find((e) => e.text)?.text || `슬라이드 ${idx + 1}`;
    const isDark = isDarkBgCss(slide.bg);

    row.innerHTML = `
      <span class="slide-num-label">${idx + 1}</span>
      <div class="slide-thumb-card" style="position:relative;background:${slide.bg}; color:${isDark ? '#fff' : '#0f172a'};">
        ${slide.hidden ? '<span class="slide-thumb-hidden-tag">숨김</span>' : ''}
        <div style="font-weight:700; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">
          ${escapeHtml(firstText.split('\n')[0])}
        </div>
      </div>
    `;
    listEl.appendChild(row);
  });
}

function renderCurrentSlideStage() {
  const stage = document.getElementById('pptSlideStage');
  const slide = pptDeck[currentSlideIndex];
  if (!stage || !slide) return;

  const dims = getPptStageDims();
  stage.style.width = `${dims.w}px`;
  stage.style.height = `${dims.h}px`;
  stage.style.background = slide.bg || '#ffffff';
  stage.innerHTML = '';

  const notesArea = document.getElementById('pptSpeakerNotes');
  if (notesArea) notesArea.value = slide.notes || '';

  slide.elements.forEach((el, elIdx) => {
    const item = document.createElement('div');
    const shapeCls = ['circle', 'roundRect', 'callout', 'line', 'arrow', 'chart'].includes(el.type)
      ? ` ppt-shape-${el.type}`
      : '';
    item.className = `ppt-item${shapeCls}${el.id === selectedElementId ? ' selected' : ''}`;
    item.dataset.elId = el.id;
    item.style.left = `${el.x}px`;
    item.style.top = `${el.y}px`;
    item.style.width = `${el.w}px`;
    item.style.height = `${el.h}px`;
    item.style.zIndex = String(10 + elIdx);
    item.style.opacity = typeof el.opacity === 'number' ? String(el.opacity) : '1';
    if (el.rotate) item.style.transform = `rotate(${el.rotate}deg)`;

    if (el.type === 'arrow' || el.type === 'line') {
      item.style.background = 'transparent';
    } else {
      item.style.background = el.bg || 'transparent';
    }
    item.style.color = el.color || '#0f172a';
    item.style.fontFamily = el.fontFamily || "'Malgun Gothic', sans-serif";
    item.style.fontSize = `${el.fontSize || 20}px`;
    item.style.fontWeight = el.bold ? '700' : '400';
    item.style.fontStyle = el.italic ? 'italic' : 'normal';
    const decos = [];
    if (el.underline) decos.push('underline');
    if (el.strike) decos.push('line-through');
    item.style.textDecoration = decos.join(' ') || 'none';
    item.style.textAlign = el.align || 'left';
    item.style.lineHeight = String(el.lineHeight || 1.4);

    if (el.type === 'box' || el.type === 'callout' || el.type === 'roundRect') {
      item.style.borderRadius = typeof el.borderRadius === 'number' ? `${el.borderRadius}px` : (el.type === 'roundRect' ? '18px' : '8px');
      item.style.padding = '16px';
    } else if (typeof el.borderRadius === 'number' && el.type !== 'circle') {
      item.style.borderRadius = `${el.borderRadius}px`;
    }
    if (el.borderWidth && el.borderWidth > 0 && el.type !== 'arrow' && el.type !== 'line') {
      item.style.border = `${el.borderWidth}px solid ${el.borderColor || '#64748b'}`;
    }

    item.addEventListener('mousedown', (e) => {
      if (e.target.classList.contains('ppt-resize-handle') || e.target.classList.contains('ppt-rotate-handle')) return;
      e.stopPropagation();
      if (selectedElementId !== el.id) {
        selectedElementId = el.id;
        renderCurrentSlideStage();
        renderPptInspector();
        const fresh = stage.querySelector(`.ppt-item[data-el-id="${el.id}"]`);
        if (fresh) startDraggingElement(e, el, fresh);
        return;
      }
      startDraggingElement(e, el, item);
    });

    if (el.type === 'arrow') {
      item.insertAdjacentHTML('beforeend', buildPptArrowSvg(el));
      const editable = document.createElement('div');
      editable.className = 'ppt-text-inner';
      editable.contentEditable = 'true';
      editable.style.position = 'relative';
      editable.style.zIndex = '2';
      editable.style.justifyContent = 'center';
      editable.style.textAlign = el.align || 'center';
      editable.innerText = el.text || '';
      editable.addEventListener('mousedown', (e) => { if (document.activeElement === editable) e.stopPropagation(); });
      editable.addEventListener('input', () => { el.text = editable.innerText; savePptState(); });
      item.appendChild(editable);
    } else if (el.type === 'line') {
      const ln = document.createElement('div');
      ln.style.width = '100%';
      ln.style.height = `${Math.max(2, el.borderWidth || 3)}px`;
      ln.style.background = el.borderColor || el.color || '#334155';
      ln.style.position = 'absolute';
      ln.style.top = '50%';
      ln.style.transform = 'translateY(-50%)';
      item.appendChild(ln);
    } else if (el.type === 'chart') {
      item.innerHTML = buildPptChartSvg(el);
      item.ondblclick = (e) => { e.stopPropagation(); editSelectedPptChartData(); };
    } else if (el.type === 'text' || el.type === 'box' || el.type === 'roundRect' || el.type === 'circle' || el.type === 'callout') {
      const editable = document.createElement('div');
      editable.className = 'ppt-text-inner';
      editable.contentEditable = 'true';
      editable.style.justifyContent = el.valign === 'middle' ? 'center' : (el.valign === 'bottom' ? 'flex-end' : 'flex-start');
      editable.innerText = el.text || '';
      editable.addEventListener('mousedown', (e) => {
        if (document.activeElement === editable) e.stopPropagation();
      });
      editable.addEventListener('input', () => {
        el.text = editable.innerText;
        savePptState();
        renderPptThumbnails();
      });
      item.appendChild(editable);
    } else if (el.type === 'image') {
      const img = document.createElement('img');
      img.src = el.src;
      img.style.width = '100%';
      img.style.height = '100%';
      img.style.objectFit = 'contain';
      img.draggable = false;
      item.appendChild(img);
    } else if (el.type === 'table') {
      const tbl = document.createElement('table');
      (el.rows || []).forEach((r, rIdx) => {
        const tr = document.createElement('tr');
        r.forEach((cellVal, cIdx) => {
          const cellEl = document.createElement(rIdx === 0 ? 'th' : 'td');
          cellEl.contentEditable = 'true';
          cellEl.innerText = cellVal;
          cellEl.addEventListener('input', () => {
            el.rows[rIdx][cIdx] = cellEl.innerText;
            savePptState();
          });
          tr.appendChild(cellEl);
        });
        tbl.appendChild(tr);
      });
      item.appendChild(tbl);
    }

    // 8-point resize handles + rotate handle on selected element
    if (el.id === selectedElementId) {
      ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].forEach((dir) => {
        const h = document.createElement('div');
        h.className = 'ppt-resize-handle';
        h.dataset.dir = dir;
        h.addEventListener('mousedown', (e) => startResizingElement(e, el, item, dir));
        item.appendChild(h);
      });
      const rotH = document.createElement('div');
      rotH.className = 'ppt-rotate-handle';
      rotH.title = '드래그하여 회전';
      rotH.addEventListener('mousedown', (e) => startRotatingElement(e, el, item));
      item.appendChild(rotH);
    }

    stage.appendChild(item);
  });

  if (pptShowSlideNumbers || pptFooterText) {
    const ftr = document.createElement('div');
    ftr.className = 'ppt-slide-footer-bar';
    if (isDarkBgCss(slide.bg)) ftr.style.color = 'rgba(226,232,240,0.8)';
    ftr.innerHTML = `<span>${escapeHtml(pptFooterText)}</span><span>${pptShowSlideNumbers ? `${currentSlideIndex + 1} / ${pptDeck.length}` : ''}</span>`;
    stage.appendChild(ftr);
  }
}

function startDraggingElement(e, el, itemEl) {
  if (e.target.isContentEditable && document.activeElement === e.target) return;
  const stage = document.getElementById('pptSlideStage');
  const scale = getEffectivePptScale(stage);
  const startX = e.clientX;
  const startY = e.clientY;
  const origX = el.x;
  const origY = el.y;
  let moved = false;

  function onMove(moveEvt) {
    const dx = (moveEvt.clientX - startX) / scale;
    const dy = (moveEvt.clientY - startY) / scale;
    if (!moved && Math.hypot(dx, dy) > 2) {
      pushPptUndo();
      moved = true;
    }
    if (!moved) return;
    const dims = getPptStageDims();
    el.x = Math.max(-40, Math.min(dims.w - 20, Math.round(origX + dx)));
    el.y = Math.max(-40, Math.min(dims.h - 20, Math.round(origY + dy)));
    itemEl.style.left = `${el.x}px`;
    itemEl.style.top = `${el.y}px`;
  }
  function onUp() {
    window.removeEventListener('mousemove', onMove);
    window.removeEventListener('mouseup', onUp);
    if (moved) {
      savePptState();
      renderPptInspector();
    }
  }
  window.addEventListener('mousemove', onMove);
  window.addEventListener('mouseup', onUp);
}

function startResizingElement(e, el, itemEl, dir) {
  e.stopPropagation();
  e.preventDefault();
  pushPptUndo();
  const stage = document.getElementById('pptSlideStage');
  const scale = getEffectivePptScale(stage);
  const sx = e.clientX;
  const sy = e.clientY;
  const ox = el.x, oy = el.y, ow = el.w, oh = el.h;

  function onMove(me) {
    const dx = (me.clientX - sx) / scale;
    const dy = (me.clientY - sy) / scale;
    let nx = ox, ny = oy, nw = ow, nh = oh;
    if (dir.includes('e')) nw = Math.max(24, ow + dx);
    if (dir.includes('s')) nh = Math.max(18, oh + dy);
    if (dir.includes('w')) { nw = Math.max(24, ow - dx); nx = ox + (ow - nw); }
    if (dir.includes('n')) { nh = Math.max(18, oh - dy); ny = oy + (oh - nh); }
    el.x = Math.round(nx); el.y = Math.round(ny);
    el.w = Math.round(nw); el.h = Math.round(nh);
    itemEl.style.left = `${el.x}px`;
    itemEl.style.top = `${el.y}px`;
    itemEl.style.width = `${el.w}px`;
    itemEl.style.height = `${el.h}px`;
  }
  function onUp() {
    window.removeEventListener('mousemove', onMove);
    window.removeEventListener('mouseup', onUp);
    savePptState();
    renderCurrentSlideStage();
    renderPptInspector();
  }
  window.addEventListener('mousemove', onMove);
  window.addEventListener('mouseup', onUp);
}

function startRotatingElement(e, el, itemEl) {
  e.stopPropagation();
  e.preventDefault();
  pushPptUndo();
  const rect = itemEl.getBoundingClientRect();
  const cx = rect.left + rect.width / 2;
  const cy = rect.top + rect.height / 2;
  function onMove(me) {
    const rad = Math.atan2(me.clientY - cy, me.clientX - cx);
    let deg = Math.round((rad * 180) / Math.PI + 90);
    if (me.shiftKey) deg = Math.round(deg / 15) * 15;
    el.rotate = ((deg % 360) + 360) % 360;
    itemEl.style.transform = `rotate(${el.rotate}deg)`;
  }
  function onUp() {
    window.removeEventListener('mousemove', onMove);
    window.removeEventListener('mouseup', onUp);
    savePptState();
    renderPptInspector();
  }
  window.addEventListener('mousemove', onMove);
  window.addEventListener('mouseup', onUp);
}

function deselectPptElement(e) {
  if (e.target.id === 'pptSlideStage' || e.target.classList.contains('ppt-stage-wrapper')) {
    selectedElementId = null;
    renderCurrentSlideStage();
    renderPptInspector();
  }
}

function renderPptInspector() {
  const body = document.getElementById('pptInspectorBody');
  if (!body) return;
  const slide = pptDeck[currentSlideIndex];
  const el = slide?.elements.find((item) => item.id === selectedElementId);

  if (!el) {
    body.innerHTML = `<p class="inspector-empty">슬라이드의 텍스트·도형·표·차트를 클릭하면 위치, 회전, 투명도, 테두리, 정렬, 순서를 정밀하게 편집할 수 있습니다.</p>
      <div style="margin-top:8px;display:flex;flex-direction:column;gap:6px;">
        <button class="r-wide-btn" onclick="addPptElement('text')">+ 텍스트 상자</button>
        <button class="r-wide-btn" onclick="addPptElement('roundRect')">+ 둥근 사각형</button>
        <button class="r-wide-btn" onclick="addPptElement('chart')">+ 막대 차트</button>
      </div>`;
    return;
  }

  const extraTableHtml = el.type === 'table' ? `
    <div style="margin-top:8px;padding-top:8px;border-top:1px solid #d2d0ce;">
      <label style="font-size:11px;font-weight:700;color:#605e5c;display:block;margin-bottom:4px;">표 행 / 열 편집</label>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:4px;">
        <button class="r-wide-btn" onclick="modifySelectedPptTable('addRow')">+ 행 추가</button>
        <button class="r-wide-btn" onclick="modifySelectedPptTable('delRow')">- 행 삭제</button>
        <button class="r-wide-btn" onclick="modifySelectedPptTable('addCol')">+ 열 추가</button>
        <button class="r-wide-btn" onclick="modifySelectedPptTable('delCol')">- 열 삭제</button>
      </div>
    </div>` : '';

  const extraChartHtml = el.type === 'chart' ? `
    <div style="margin-top:8px;padding-top:8px;border-top:1px solid #d2d0ce;">
      <button class="r-wide-btn" style="width:100%;" onclick="editSelectedPptChartData()">📊 차트 데이터 편집</button>
    </div>` : '';

  body.innerHTML = `
    <div class="prop-grid-2">
      <div class="prop-row"><label>가로 (X)</label><input type="number" value="${Math.round(el.x)}" onchange="updateSelectedPptProp('x', Number(this.value))" /></div>
      <div class="prop-row"><label>세로 (Y)</label><input type="number" value="${Math.round(el.y)}" onchange="updateSelectedPptProp('y', Number(this.value))" /></div>
      <div class="prop-row"><label>너비 (W)</label><input type="number" value="${Math.round(el.w)}" onchange="updateSelectedPptProp('w', Number(this.value))" /></div>
      <div class="prop-row"><label>높이 (H)</label><input type="number" value="${Math.round(el.h)}" onchange="updateSelectedPptProp('h', Number(this.value))" /></div>
      <div class="prop-row"><label>회전 (°)</label><input type="number" value="${Math.round(el.rotate || 0)}" onchange="updateSelectedPptProp('rotate', Number(this.value))" /></div>
      <div class="prop-row"><label>투명도 (%)</label><input type="number" min="10" max="100" value="${Math.round((el.opacity ?? 1) * 100)}" onchange="updateSelectedPptProp('opacity', Math.max(0.1, Math.min(1, Number(this.value)/100)))" /></div>
    </div>
    <div class="prop-grid-2">
      <div class="prop-row"><label>글자 크기</label><input type="number" value="${el.fontSize || 20}" onchange="updateSelectedPptProp('fontSize', Number(this.value))" /></div>
      <div class="prop-row"><label>정렬</label>
        <select onchange="updateSelectedPptProp('align', this.value)">
          <option value="left" ${el.align === 'left' ? 'selected' : ''}>왼쪽</option>
          <option value="center" ${el.align === 'center' ? 'selected' : ''}>가운데</option>
          <option value="right" ${el.align === 'right' ? 'selected' : ''}>오른쪽</option>
        </select>
      </div>
    </div>
    <div class="prop-grid-2">
      <div class="prop-row"><label>글자 색</label><input type="color" value="${el.color && el.color.startsWith('#') ? el.color : '#0f172a'}" onchange="updateSelectedPptProp('color', this.value)" style="height:28px;" /></div>
      <div class="prop-row"><label>채우기 색</label><input type="color" value="${el.bg && el.bg.startsWith('#') ? el.bg : '#ffffff'}" onchange="updateSelectedPptProp('bg', this.value)" style="height:28px;" /></div>
      <div class="prop-row"><label>테두리 색</label><input type="color" value="${el.borderColor || '#64748b'}" onchange="updateSelectedPptProp('borderColor', this.value)" style="height:28px;" /></div>
      <div class="prop-row"><label>테두리 굵기</label><input type="number" min="0" max="12" value="${el.borderWidth || 0}" onchange="updateSelectedPptProp('borderWidth', Number(this.value))" /></div>
    </div>
    <div style="display:flex;gap:4px;margin-top:6px;">
      <button class="r-wide-btn" style="flex:1;" onclick="toggleSelectedPptBold()"><b>B</b></button>
      <button class="r-wide-btn" style="flex:1;" onclick="toggleSelectedPptProp('italic')"><i>I</i></button>
      <button class="r-wide-btn" style="flex:1;" onclick="toggleSelectedPptProp('underline')"><u>U</u></button>
      <button class="r-wide-btn" style="flex:1;" onclick="toggleSelectedPptProp('strike')"><s>S</s></button>
    </div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:4px;margin-top:6px;">
      <button class="r-wide-btn" onclick="reorderSelectedPptElement('front')">맨 앞으로</button>
      <button class="r-wide-btn" onclick="reorderSelectedPptElement('back')">맨 뒤로</button>
      <button class="r-wide-btn" onclick="alignSelectedPptElement('center')">가로 중앙</button>
      <button class="r-wide-btn" onclick="alignSelectedPptElement('middle')">세로 중앙</button>
    </div>
    ${extraTableHtml}
    ${extraChartHtml}
    <div style="display:flex;gap:6px;margin-top:8px;">
      <button class="r-wide-btn" style="flex:1;" onclick="duplicateSelectedPptElement()">복제</button>
      <button class="r-wide-btn" style="flex:1;color:#a4262c;" onclick="deleteSelectedPptElement()">삭제</button>
    </div>
  `;
}

function updateSelectedPptProp(key, val) {
  const slide = pptDeck[currentSlideIndex];
  const el = slide?.elements.find((item) => item.id === selectedElementId);
  if (!el) return;
  pushPptUndo();
  el[key] = val;
  savePptState();
  renderCurrentSlideStage();
  renderPptInspector();
}

function nudgeSelectedPptFontSize(delta) {
  const slide = pptDeck[currentSlideIndex];
  const el = slide?.elements.find((item) => item.id === selectedElementId);
  if (!el) return;
  pushPptUndo();
  el.fontSize = Math.max(10, (el.fontSize || 20) + delta);
  savePptState();
  renderCurrentSlideStage();
  renderPptInspector();
}

function toggleSelectedPptBold() {
  toggleSelectedPptProp('bold');
}

function toggleSelectedPptProp(prop) {
  const slide = pptDeck[currentSlideIndex];
  const el = slide?.elements.find((item) => item.id === selectedElementId);
  if (!el) return;
  pushPptUndo();
  el[prop] = !el[prop];
  savePptState();
  renderCurrentSlideStage();
  renderPptInspector();
}

function togglePptBullets() {
  const slide = pptDeck[currentSlideIndex];
  const el = slide?.elements.find((item) => item.id === selectedElementId);
  if (!el || typeof el.text !== 'string') return;
  pushPptUndo();
  const lines = el.text.split('\n');
  const allBulleted = lines.every((l) => !l.trim() || l.trim().startsWith('•'));
  el.text = lines.map((l) => {
    if (!l.trim()) return l;
    return allBulleted ? l.replace(/^\s*•\s?/, '') : `• ${l.trim()}`;
  }).join('\n');
  savePptState();
  renderCurrentSlideStage();
}

function copyPptElement() {
  const slide = pptDeck[currentSlideIndex];
  const el = slide?.elements.find((item) => item.id === selectedElementId);
  if (!el) return;
  pptClipboard = JSON.parse(JSON.stringify(el));
  showToast('개체가 복사되었습니다.');
}

function cutPptElement() {
  copyPptElement();
  deleteSelectedPptElement();
}

function pastePptElement() {
  if (!pptClipboard) return;
  const slide = pptDeck[currentSlideIndex];
  if (!slide) return;
  pushPptUndo();
  const clone = JSON.parse(JSON.stringify(pptClipboard));
  clone.id = 'el_' + Date.now() + '_' + Math.random().toString(36).slice(2, 5);
  clone.x += 24;
  clone.y += 24;
  slide.elements.push(clone);
  selectedElementId = clone.id;
  savePptState();
  renderPptWorkspace();
}

function duplicateSelectedPptElement() {
  copyPptElement();
  pastePptElement();
}

function reorderSelectedPptElement(dir) {
  const slide = pptDeck[currentSlideIndex];
  if (!slide || !selectedElementId) return;
  const idx = slide.elements.findIndex((e) => e.id === selectedElementId);
  if (idx === -1) return;
  pushPptUndo();
  const [item] = slide.elements.splice(idx, 1);
  if (dir === 'front') slide.elements.push(item);
  else if (dir === 'back') slide.elements.unshift(item);
  else if (dir === 'forward') slide.elements.splice(Math.min(slide.elements.length, idx + 1), 0, item);
  else slide.elements.splice(Math.max(0, idx - 1), 0, item);
  savePptState();
  renderCurrentSlideStage();
}

function alignSelectedPptElement(edge) {
  const slide = pptDeck[currentSlideIndex];
  const el = slide?.elements.find((item) => item.id === selectedElementId);
  if (!el) return;
  pushPptUndo();
  const dims = getPptStageDims();
  if (edge === 'left') el.x = 40;
  else if (edge === 'center') el.x = Math.round((dims.w - el.w) / 2);
  else if (edge === 'right') el.x = Math.max(0, dims.w - el.w - 40);
  else if (edge === 'top') el.y = 40;
  else if (edge === 'middle') el.y = Math.round((dims.h - el.h) / 2);
  else if (edge === 'bottom') el.y = Math.max(0, dims.h - el.h - 40);
  savePptState();
  renderCurrentSlideStage();
  renderPptInspector();
}

function deleteSelectedPptElement() {
  const slide = pptDeck[currentSlideIndex];
  if (!slide || !selectedElementId) return;
  pushPptUndo();
  slide.elements = slide.elements.filter((e) => e.id !== selectedElementId);
  selectedElementId = null;
  savePptState();
  renderPptWorkspace();
}

function buildElementsForLayout(layout, bgCss) {
  const dark = isDarkBgCss(bgCss);
  const fg = dark ? '#ffffff' : '#0f172a';
  const sub = dark ? '#cbd5e1' : '#475569';
  const cardBg = dark ? 'rgba(255,255,255,0.1)' : '#f8fafc';
  const stamp = Date.now();
  if (layout === 'blank') return [];
  if (layout === 'title') {
    return [
      { id: `el_${stamp}_1`, type: 'text', x: 70, y: 170, w: 820, h: 90, text: '프레젠테이션 제목', fontSize: 44, color: fg, bg: 'transparent', bold: true, align: 'center', valign: 'middle' },
      { id: `el_${stamp}_2`, type: 'text', x: 130, y: 275, w: 700, h: 55, text: '부제 또는 발표자 / 날짜', fontSize: 22, color: sub, bg: 'transparent', bold: false, align: 'center' },
    ];
  }
  if (layout === 'twoCol') {
    return [
      { id: `el_${stamp}_1`, type: 'text', x: 60, y: 40, w: 840, h: 60, text: '2단 비교 제목', fontSize: 32, color: fg, bg: 'transparent', bold: true, align: 'left' },
      { id: `el_${stamp}_2`, type: 'roundRect', x: 60, y: 125, w: 405, h: 350, text: '• 왼쪽 항목 1\n• 왼쪽 항목 2', fontSize: 20, color: fg, bg: cardBg, bold: false, align: 'left' },
      { id: `el_${stamp}_3`, type: 'roundRect', x: 495, y: 125, w: 405, h: 350, text: '• 오른쪽 항목 1\n• 오른쪽 항목 2', fontSize: 20, color: fg, bg: cardBg, bold: false, align: 'left' },
    ];
  }
  if (layout === 'caption') {
    return [
      { id: `el_${stamp}_1`, type: 'text', x: 60, y: 80, w: 280, h: 120, text: '핵심 캡션 제목', fontSize: 30, color: fg, bg: 'transparent', bold: true, align: 'left' },
      { id: `el_${stamp}_2`, type: 'text', x: 60, y: 220, w: 280, h: 200, text: '보조 설명 문구를 여기에 작성하세요.', fontSize: 18, color: sub, bg: 'transparent', bold: false, align: 'left' },
      { id: `el_${stamp}_3`, type: 'roundRect', x: 380, y: 60, w: 520, h: 420, text: '주요 콘텐츠 / 이미지 영역', fontSize: 22, color: sub, bg: cardBg, bold: false, align: 'center', valign: 'middle' },
    ];
  }
  return [
    { id: `el_${stamp}_1`, type: 'text', x: 60, y: 45, w: 840, h: 60, text: `슬라이드 ${pptDeck.length + 1} 제목`, fontSize: 32, color: fg, bg: 'transparent', bold: true, align: 'left' },
    { id: `el_${stamp}_2`, type: 'box', x: 60, y: 130, w: 840, h: 330, text: '• 핵심 내용을 여기에 작성하세요.', fontSize: 20, color: fg, bg: cardBg, bold: false, align: 'left' },
  ];
}

function addPptSlide(layout = 'titleContent') {
  pushPptUndo();
  const bg = '#ffffff';
  pptDeck.splice(currentSlideIndex + 1, 0, {
    id: 'slide_' + Date.now(),
    bg,
    layout,
    transition: 'fade',
    notes: '',
    elements: buildElementsForLayout(layout, bg),
  });
  currentSlideIndex++;
  selectedElementId = null;
  savePptState();
  renderPptWorkspace();
}

function applyPptSlideLayout(layout) {
  const slide = pptDeck[currentSlideIndex];
  if (!slide) return;
  if (slide.elements.length > 0 && !confirm('현재 슬라이드 구성을 선택한 레이아웃으로 교체할까요? (실행 취소 가능)')) {
    return;
  }
  pushPptUndo();
  slide.layout = layout;
  slide.elements = buildElementsForLayout(layout, slide.bg);
  selectedElementId = null;
  savePptState();
  renderPptWorkspace();
  showToast('슬라이드 레이아웃이 적용되었습니다.');
}

function movePptSlide(delta) {
  const target = currentSlideIndex + delta;
  if (target < 0 || target >= pptDeck.length) return;
  pushPptUndo();
  const [s] = pptDeck.splice(currentSlideIndex, 1);
  pptDeck.splice(target, 0, s);
  currentSlideIndex = target;
  savePptState();
  renderPptWorkspace();
}

function toggleHidePptSlide() {
  const slide = pptDeck[currentSlideIndex];
  if (!slide) return;
  pushPptUndo();
  slide.hidden = !slide.hidden;
  savePptState();
  renderPptWorkspace();
  showToast(slide.hidden ? '슬라이드 쇼에서 이 슬라이드를 숨깁니다.' : '슬라이드 숨김이 해제되었습니다.');
}

function duplicatePptSlide() {
  const current = pptDeck[currentSlideIndex];
  if (!current) return;
  pushPptUndo();
  const clone = JSON.parse(JSON.stringify(current));
  clone.id = 'slide_' + Date.now();
  pptDeck.splice(currentSlideIndex + 1, 0, clone);
  currentSlideIndex++;
  savePptState();
  renderPptWorkspace();
}

function deletePptSlide() {
  if (pptDeck.length <= 1) {
    showToast('최소 1장의 슬라이드는 남아있어야 합니다.');
    return;
  }
  pushPptUndo();
  pptDeck.splice(currentSlideIndex, 1);
  currentSlideIndex = Math.max(0, currentSlideIndex - 1);
  selectedElementId = null;
  savePptState();
  renderPptWorkspace();
}

function addPptElement(type) {
  const slide = pptDeck[currentSlideIndex];
  if (!slide) return;
  pushPptUndo();
  const newId = 'el_' + Date.now();
  const dark = isDarkBgCss(slide.bg);
  const fg = dark ? '#ffffff' : '#0f172a';
  if (type === 'text') {
    slide.elements.push({ id: newId, type: 'text', x: 120, y: 150, w: 500, h: 70, text: '텍스트를 입력하세요', fontSize: 24, color: fg, bg: 'transparent', bold: false, align: 'left' });
  } else if (type === 'box') {
    slide.elements.push({ id: newId, type: 'box', x: 150, y: 160, w: 320, h: 180, text: '도형 / 카드 텍스트', fontSize: 20, color: '#0f172a', bg: '#eff6ff', bold: true, align: 'center', valign: 'middle' });
  } else if (type === 'roundRect') {
    slide.elements.push({ id: newId, type: 'roundRect', x: 160, y: 160, w: 320, h: 180, text: '둥근 사각형', fontSize: 20, color: '#0f172a', bg: '#ecfdf5', bold: true, align: 'center', valign: 'middle', borderRadius: 18, borderColor: '#10b981', borderWidth: 2 });
  } else if (type === 'circle') {
    slide.elements.push({ id: newId, type: 'circle', x: 340, y: 160, w: 180, h: 180, text: '핵심', fontSize: 22, color: '#ffffff', bg: '#b7472a', bold: true, align: 'center', valign: 'middle' });
  } else if (type === 'arrow') {
    slide.elements.push({ id: newId, type: 'arrow', x: 260, y: 210, w: 220, h: 90, text: '다음 단계', fontSize: 16, color: '#ffffff', bg: '#2b579a', bold: true, align: 'center' });
  } else if (type === 'line') {
    slide.elements.push({ id: newId, type: 'line', x: 120, y: 240, w: 680, h: 20, borderColor: fg, borderWidth: 3 });
  } else if (type === 'callout') {
    slide.elements.push({ id: newId, type: 'callout', x: 200, y: 170, w: 340, h: 120, text: '핵심 포인트 설명', fontSize: 18, color: '#1e293b', bg: '#fef3c7', bold: false, align: 'left', borderColor: '#f59e0b', borderWidth: 2, borderRadius: 14 });
  } else if (type === 'chart') {
    slide.elements.push({
      id: newId, type: 'chart', x: 180, y: 130, w: 540, h: 290, bg: '#ffffff', borderColor: '#cbd5e1', borderWidth: 1, borderRadius: 10,
      chartData: { title: '분기별 매출 현황', labels: ['1Q', '2Q', '3Q', '4Q'], values: [42, 68, 55, 92], color: '#b7472a' },
    });
  } else if (type === 'table') {
    slide.elements.push({
      id: newId, type: 'table', x: 100, y: 160, w: 720, h: 200,
      rows: [['구분', '주요 항목', '비고'], ['항목 1', '세부 내용을 입력하세요', '완료'], ['항목 2', '세부 내용을 입력하세요', '진행중']],
      fontSize: 16, color: '#0f172a', bg: '#ffffff',
    });
  }
  selectedElementId = newId;
  savePptState();
  renderPptWorkspace();
}

function modifySelectedPptTable(action) {
  const slide = pptDeck[currentSlideIndex];
  const el = slide?.elements.find((item) => item.id === selectedElementId);
  if (!el || el.type !== 'table' || !Array.isArray(el.rows)) {
    showToast('먼저 슬라이드 안의 표를 선택해 주세요.');
    return;
  }
  pushPptUndo();
  const cols = el.rows[0]?.length || 3;
  if (action === 'addRow') el.rows.push(new Array(cols).fill('새 내용'));
  else if (action === 'delRow' && el.rows.length > 1) el.rows.pop();
  else if (action === 'addCol') el.rows.forEach((r, i) => r.push(i === 0 ? '새 열' : '내용'));
  else if (action === 'delCol' && cols > 1) el.rows.forEach((r) => r.pop());
  savePptState();
  renderCurrentSlideStage();
}

function editSelectedPptChartData() {
  const slide = pptDeck[currentSlideIndex];
  const el = slide?.elements.find((item) => item.id === selectedElementId);
  if (!el || el.type !== 'chart') return;
  const cd = el.chartData || { title: '차트', labels: ['A', 'B', 'C'], values: [10, 20, 30], color: '#b7472a' };
  const title = prompt('차트 제목:', cd.title);
  if (title === null) return;
  const labels = prompt('항목 이름 (쉼표 구분):', (cd.labels || []).join(','));
  if (labels === null) return;
  const values = prompt('숫자 값 (쉼표 구분):', (cd.values || []).join(','));
  if (values === null) return;
  pushPptUndo();
  el.chartData = {
    ...cd,
    title: title.trim() || '차트',
    labels: labels.split(',').map((s) => s.trim()).filter(Boolean),
    values: values.split(',').map((s) => parseFloat(s.trim()) || 0),
  };
  savePptState();
  renderCurrentSlideStage();
}

function applySlideTheme(bgCss, isDark = false) {
  const slide = pptDeck[currentSlideIndex];
  if (!slide) return;
  pushPptUndo();
  slide.bg = bgCss;
  slide.elements.forEach((el) => {
    if (el.type === 'text' && (!el.bg || el.bg === 'transparent')) {
      el.color = isDark ? '#ffffff' : '#0f172a';
    }
  });
  savePptState();
  renderPptWorkspace();
}

function applyCurrentBgToAllSlides() {
  const cur = pptDeck[currentSlideIndex];
  if (!cur) return;
  pushPptUndo();
  pptDeck.forEach((s) => { s.bg = cur.bg; });
  savePptState();
  renderPptWorkspace();
  showToast('현재 배경이 모든 슬라이드에 적용되었습니다.');
}

function setPptAspectRatio(ratio) {
  pptAspectRatio = ratio === '4:3' ? '4:3' : '16:9';
  renderPptWorkspace();
  showToast(`슬라이드 크기: ${pptAspectRatio}`);
}

function togglePptSlideNumbers() {
  pptShowSlideNumbers = !pptShowSlideNumbers;
  renderPptWorkspace();
  showToast(pptShowSlideNumbers ? '슬라이드 번호 표시' : '슬라이드 번호 숨김');
}

function promptPptFooterText() {
  const txt = prompt('슬라이드 바닥글 텍스트 (비워두면 제거):', pptFooterText);
  if (txt === null) return;
  pptFooterText = txt.trim();
  renderPptWorkspace();
}

function setSlideTransition(effect) {
  const slide = pptDeck[currentSlideIndex];
  if (!slide) return;
  slide.transition = effect;
  savePptState();
  syncPptRibbonIndicators();
  showToast(`화면 전환 효과: ${effect}`);
}

function applyTransitionToAll() {
  const eff = pptDeck[currentSlideIndex]?.transition || 'fade';
  pptDeck.forEach((s) => { s.transition = eff; });
  savePptState();
  showToast(`모든 슬라이드에 '${eff}' 전환이 적용되었습니다.`);
}

function togglePptNotesBar() {
  const bar = document.querySelector('.ppt-bottom-notes');
  if (!bar) return;
  bar.style.display = bar.style.display === 'none' ? 'flex' : 'none';
}

function triggerPptImageUpload() {
  document.getElementById('pptImgInput').click();
}

function handlePptImageFile(event) {
  const file = event.target.files[0];
  if (!file) return;
  event.target.value = '';
  const reader = new FileReader();
  reader.onload = () => {
    pushPptUndo();
    const slide = pptDeck[currentSlideIndex];
    const newId = 'el_' + Date.now();
    slide.elements.push({ id: newId, type: 'image', x: 200, y: 120, w: 420, h: 280, src: reader.result });
    selectedElementId = newId;
    savePptState();
    renderPptWorkspace();
  };
  reader.readAsDataURL(file);
}

function changeSlideBackground(bgHex) {
  const slide = pptDeck[currentSlideIndex];
  if (!slide) return;
  pushPptUndo();
  slide.bg = bgHex;
  savePptState();
  renderPptWorkspace();
}

function saveCurrentSpeakerNotes(val) {
  const slide = pptDeck[currentSlideIndex];
  if (!slide) return;
  slide.notes = val;
  savePptState();
}

function updatePresTimer() {
  const el = document.getElementById('presentationTimer');
  if (!el || !pptPresenterStartTs) return;
  const sec = Math.floor((Date.now() - pptPresenterStartTs) / 1000);
  el.textContent = `${String(Math.floor(sec / 60)).padStart(2, '0')}:${String(sec % 60).padStart(2, '0')}`;
}

function togglePresentationNotes() {
  pptShowPresNotes = !pptShowPresNotes;
  const hud = document.getElementById('pptPresNotesHud');
  if (!hud) return;
  const slide = pptDeck[presentationIndex];
  hud.textContent = slide?.notes ? `노트: ${slide.notes}` : '발표자 노트가 없습니다.';
  hud.classList.toggle('hidden', !pptShowPresNotes);
}

function togglePresentationLaser() {
  pptLaserMode = !pptLaserMode;
  document.getElementById('pptPresentationModal')?.classList.toggle('laser-active', pptLaserMode);
}

function startSlideShow() {
  presentationIndex = currentSlideIndex;
  if (pptDeck[presentationIndex]?.hidden) {
    const firstVis = pptDeck.findIndex((s) => !s.hidden);
    if (firstVis >= 0) presentationIndex = firstVis;
  }
  const modal = document.getElementById('pptPresentationModal');
  modal.classList.remove('hidden');
  pptPresenterStartTs = Date.now();
  clearInterval(pptPresenterTimerId);
  pptPresenterTimerId = setInterval(updatePresTimer, 1000);
  updatePresTimer();

  if (!modal.dataset.laserBound) {
    modal.dataset.laserBound = '1';
    modal.addEventListener('mousemove', (e) => {
      if (!pptLaserMode) return;
      const dot = document.getElementById('pptLaserDot');
      if (dot) {
        dot.style.left = `${e.clientX}px`;
        dot.style.top = `${e.clientY}px`;
      }
    });
  }

  if (modal.requestFullscreen) modal.requestFullscreen().catch(() => {});
  renderPresentationSlide();
}

function closeSlideShow() {
  const modal = document.getElementById('pptPresentationModal');
  modal.classList.add('hidden');
  clearInterval(pptPresenterTimerId);
  pptPresenterTimerId = null;
  pptLaserMode = false;
  modal.classList.remove('laser-active');
  if (document.fullscreenElement && document.exitFullscreen) {
    document.exitFullscreen().catch(() => {});
  }
}

function stepPresentation(delta) {
  let next = presentationIndex + delta;
  const hasVisible = pptDeck.some((s) => !s.hidden);
  while (hasVisible && next >= 0 && next < pptDeck.length && pptDeck[next]?.hidden) {
    next += delta;
  }
  if (next < 0 || next >= pptDeck.length) return;
  presentationIndex = next;
  renderPresentationSlide();
}

function renderPresentationSlide() {
  const host = document.getElementById('presentationStageHost');
  document.getElementById('presentationPageIndicator').textContent =
    `${presentationIndex + 1} / ${pptDeck.length}`;

  const slide = pptDeck[presentationIndex];
  const dims = getPptStageDims();
  const scale = Math.min(window.innerWidth / dims.w, window.innerHeight / dims.h) * 0.94;

  const stageClone = document.createElement('div');
  const trans = slide.transition && slide.transition !== 'none' ? ` ppt-trans-${slide.transition}` : '';
  stageClone.className = `ppt-slide-stage${trans}`;
  stageClone.style.width = `${dims.w}px`;
  stageClone.style.height = `${dims.h}px`;
  stageClone.style.background = slide.bg || '#ffffff';
  stageClone.style.transform = `scale(${scale})`;

  slide.elements.forEach((el) => {
    const item = document.createElement('div');
    const shapeCls = ['circle', 'roundRect', 'callout', 'line', 'arrow', 'chart'].includes(el.type) ? ` ppt-shape-${el.type}` : '';
    item.className = `ppt-item${shapeCls}`;
    item.style.left = `${el.x}px`;
    item.style.top = `${el.y}px`;
    item.style.width = `${el.w}px`;
    item.style.height = `${el.h}px`;
    item.style.background = (el.type === 'arrow' || el.type === 'line') ? 'transparent' : (el.bg || 'transparent');
    item.style.color = el.color || '#0f172a';
    item.style.fontFamily = el.fontFamily || "'Malgun Gothic', sans-serif";
    item.style.fontSize = `${el.fontSize || 20}px`;
    item.style.fontWeight = el.bold ? '700' : '400';
    item.style.fontStyle = el.italic ? 'italic' : 'normal';
    item.style.opacity = typeof el.opacity === 'number' ? String(el.opacity) : '1';
    item.style.textAlign = el.align || 'left';
    if (el.rotate) item.style.transform = `rotate(${el.rotate}deg)`;
    if (el.type === 'box' || el.type === 'roundRect' || el.type === 'callout') {
      item.style.borderRadius = typeof el.borderRadius === 'number' ? `${el.borderRadius}px` : '8px';
      item.style.padding = '16px';
    }
    if (el.type === 'arrow') {
      item.innerHTML = `${buildPptArrowSvg(el)}<div style="position:relative;z-index:2;display:flex;align-items:center;justify-content:center;height:100%;">${escapeHtml(el.text || '')}</div>`;
    } else if (el.type === 'line') {
      item.innerHTML = `<div style="width:100%;height:${Math.max(2, el.borderWidth || 3)}px;background:${el.borderColor || el.color || '#334155'};position:absolute;top:50%;transform:translateY(-50%);"></div>`;
    } else if (el.type === 'chart') {
      item.innerHTML = buildPptChartSvg(el);
    } else if (el.type === 'text' || el.type === 'box' || el.type === 'roundRect' || el.type === 'circle' || el.type === 'callout') {
      item.style.whiteSpace = 'pre-wrap';
      item.innerText = el.text || '';
    } else if (el.type === 'image') {
      item.innerHTML = `<img src="${el.src}" style="width:100%;height:100%;object-fit:contain;" />`;
    } else if (el.type === 'table') {
      let tblHtml = '<table>';
      (el.rows || []).forEach((r, rIdx) => {
        tblHtml += '<tr>';
        r.forEach((c) => { tblHtml += rIdx === 0 ? `<th>${escapeHtml(c)}</th>` : `<td>${escapeHtml(c)}</td>`; });
        tblHtml += '</tr>';
      });
      tblHtml += '</table>';
      item.innerHTML = tblHtml;
    }
    stageClone.appendChild(item);
  });

  if (pptShowSlideNumbers || pptFooterText) {
    const ftr = document.createElement('div');
    ftr.className = 'ppt-slide-footer-bar';
    if (isDarkBgCss(slide.bg)) ftr.style.color = 'rgba(226,232,240,0.8)';
    ftr.innerHTML = `<span>${escapeHtml(pptFooterText)}</span><span>${pptShowSlideNumbers ? `${presentationIndex + 1} / ${pptDeck.length}` : ''}</span>`;
    stageClone.appendChild(ftr);
  }

  host.innerHTML = '';
  host.appendChild(stageClone);
  const hud = document.getElementById('pptPresNotesHud');
  if (hud && pptShowPresNotes) {
    hud.textContent = slide.notes ? `노트: ${slide.notes}` : '발표자 노트가 없습니다.';
  }
}

function buildPptxInstance() {
  if (typeof PptxGenJS === 'undefined') return null;
  const pptx = new PptxGenJS();
  pptx.layout = pptAspectRatio === '4:3' ? 'LAYOUT_4x3' : 'LAYOUT_16x9';
  const pxToIn = (px) => Number((px / 96).toFixed(3));

  pptDeck.forEach((s) => {
    const slide = pptx.addSlide();
    if (s.bg && s.bg !== 'transparent') {
      slide.background = { color: extractPrimaryHex(s.bg, 'FFFFFF') };
    }
    if (s.notes) slide.addNotes(s.notes);

    (s.elements || []).forEach((el) => {
      const x = pxToIn(el.x);
      const y = pxToIn(el.y);
      const w = pxToIn(el.w);
      const h = pxToIn(el.h);
      const baseColor = extractPrimaryHex(el.color, '0F172A');
      const fillHex = (el.bg && el.bg !== 'transparent') ? extractPrimaryHex(el.bg, '') : '';

      if (el.type === 'text' || el.type === 'box' || el.type === 'roundRect' || el.type === 'circle' || el.type === 'callout' || el.type === 'arrow') {
        const opts = {
          x, y, w, h,
          fontSize: Math.round((el.fontSize || 20) * 0.75),
          color: baseColor,
          bold: Boolean(el.bold),
          italic: Boolean(el.italic),
          underline: el.underline ? { style: 'sng' } : undefined,
          strike: Boolean(el.strike),
          align: el.align || 'left',
          valign: el.valign || (el.type === 'circle' || el.type === 'arrow' ? 'middle' : 'top'),
          fontFace: 'Malgun Gothic',
          rotate: el.rotate || 0,
        };
        if (fillHex) opts.fill = { color: fillHex };
        if (el.borderWidth && el.borderColor) {
          opts.line = { color: extractPrimaryHex(el.borderColor, '64748B'), pt: el.borderWidth };
        }
        if (pptx.ShapeType) {
          if (el.type === 'roundRect') opts.shape = pptx.ShapeType.roundRect;
          else if (el.type === 'circle') opts.shape = pptx.ShapeType.ellipse;
          else if (el.type === 'arrow') opts.shape = pptx.ShapeType.rightArrow;
          else if (el.type === 'callout') opts.shape = pptx.ShapeType.wedgeRoundRectCallout;
        }
        slide.addText(el.text || '', opts);
      } else if (el.type === 'line') {
        if (pptx.ShapeType) {
          slide.addShape(pptx.ShapeType.line, {
            x, y: y + h / 2, w, h: 0,
            line: { color: extractPrimaryHex(el.borderColor || el.color, '334155'), width: Math.max(1, el.borderWidth || 2) },
          });
        }
      } else if (el.type === 'chart' && el.chartData && pptx.ChartType) {
        try {
          slide.addChart(pptx.ChartType.bar, [{
            name: el.chartData.title || '값',
            labels: el.chartData.labels || [],
            values: el.chartData.values || [],
          }], { x, y, w, h, showTitle: true, title: el.chartData.title || '차트' });
        } catch (_) {}
      } else if (el.type === 'image' && el.src) {
        slide.addImage({ data: el.src, x, y, w, h });
      } else if (el.type === 'table' && Array.isArray(el.rows)) {
        slide.addTable(el.rows, {
          x, y, w, fontSize: 13,
          border: { pt: 1, color: '94a3b8' },
          fill: { color: 'FFFFFF' },
          fontFace: 'Malgun Gothic',
        });
      }
    });
  });
  return pptx;
}

async function buildPptxBase64() {
  const pptx = buildPptxInstance();
  if (!pptx) return null;
  return await pptx.write({ outputType: 'base64' });
}
window.buildPptxBase64 = buildPptxBase64;

function exportPptxFile() {
  const pptx = buildPptxInstance();
  if (!pptx) {
    showToast('PPTX 엔진을 준비 중입니다. 1초 후 다시 눌러주세요.');
    return;
  }
  const fileName = `${getCleanDocTitle()}.pptx`;
  pptx.writeFile({ fileName }).then(() => {
    showToast(`'${fileName}' 저장 완료!`);
  });
}

async function importPptxFile(file) {
  if (typeof JSZip === 'undefined') {
    showToast('PPTX 리더를 불러오는 중입니다. 1초 후 다시 시도해 주세요.');
    return;
  }
  const zip = await JSZip.loadAsync(file);

  // Lossless NewtOffice PPTX round-trip payload
  const deckEntry = zip.files['docProps/newoffice_deck.json'];
  if (deckEntry) {
    try {
      const parsedDeck = JSON.parse(await deckEntry.async('string'));
      if (Array.isArray(parsedDeck) && parsedDeck.length > 0) {
        pptDeck = parsedDeck;
        currentSlideIndex = 0;
        selectedElementId = null;
        savePptState();
        renderPptWorkspace();
        showToast(`PPTX '${file.name}' (${parsedDeck.length}장) 열기 완료!`);
        return;
      }
    } catch (_) {}
  }

  const slideFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => parseInt(a.match(/slide(\d+)\.xml/)[1], 10) - parseInt(b.match(/slide(\d+)\.xml/)[1], 10));

  if (slideFiles.length === 0) {
    showToast('PPTX 내부에서 슬라이드를 찾지 못했습니다.');
    return;
  }

  const importedDeck = [];
  for (let i = 0; i < slideFiles.length; i++) {
    const xmlStr = await zip.files[slideFiles[i]].async('string');
    const xmlDoc = new DOMParser().parseFromString(xmlStr, 'application/xml');
    const shapes = Array.from(xmlDoc.getElementsByTagName('p:sp'));
    const elements = [];
    let autoY = 60;

    shapes.forEach((sp, spIdx) => {
      const lines = Array.from(sp.getElementsByTagName('a:p'))
        .map((p) => Array.from(p.getElementsByTagName('a:t')).map((t) => t.textContent).join(''))
        .filter((line) => line.trim().length > 0);
      if (lines.length === 0) return;

      const isTitle = spIdx === 0;
      elements.push({
        id: `imp_${i}_${spIdx}`,
        type: isTitle ? 'text' : 'box',
        x: 60,
        y: autoY,
        w: 840,
        h: isTitle ? 70 : Math.min(300, Math.max(80, lines.length * 42)),
        text: lines.join('\n'),
        fontSize: isTitle ? 32 : 20,
        color: '#0f172a',
        bg: isTitle ? 'transparent' : '#f8fafc',
        bold: isTitle,
        align: 'left'
      });
      autoY += isTitle ? 90 : Math.min(310, Math.max(95, lines.length * 45));
    });

    importedDeck.push({
      id: `imp_slide_${i}`,
      bg: '#ffffff',
      notes: '',
      elements
    });
  }

  pptDeck = importedDeck;
  currentSlideIndex = 0;
  selectedElementId = null;
  savePptState();
  renderPptWorkspace();
  showToast(`PPTX '${file.name}' (${importedDeck.length}장) 열기 완료!`);
}

/* ==================== HELPERS ==================== */
function triggerBlobDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }, 200);
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
