/* NewtOffice PDF Studio (v24)
 * - PDF.js Continuous Multi-Page HiDPI Viewer, Thumbnails, Zoom/Pinch-Zoom & Text Search
 * - pdf-lib Page Operations: Merge, Extract/Split, Rotate 90°, Reorder, Delete
 * - Interactive Annotations: Korean Text Stamp (3x HiDPI PNG), Highlight, Signature Pad
 * - Home Server WeasyPrint Office -> PDF Export & PyMuPDF AI/Word/Excel Extraction
 */
(function (root) {
  'use strict';

  const PDFJS_WORKER = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';

  const state = {
    initialized: false,
    pdfBytes: null,       // Uint8Array source bytes
    pdfDoc: null,         // pdfjsLib document proxy
    pageCount: 0,
    currentPage: 1,
    baseScale: 1.0,
    externalZoomPct: 100,
    tool: 'select',       // 'select' | 'text' | 'highlight'
    annotColor: '#fde047',
    textColor: '#111827',
    textSizePx: 15,
    signColor: '#111827',
    annotations: [],      // [{ id, page, type, rx, ry, rw, rh, text, color, fontSize, dataUrl }]
    selectedAnnotId: null,
    searchQuery: '',
    searchMatches: [],    // [{ page, count }]
    searchIdx: 0,
    aiEngine: 'fast',
    showThumbs: window.innerWidth > 768,
    renderSeq: 0,
    lastPageSize: { w: 595, h: 842 },
    pageMeta: [],         // [{ pageNum, w, h, renderedScale, renderTask, scale }]
    observer: null,
    zoomRenderTimer: null,
    scrollSpyRaf: 0,
    suppressScrollSpyUntil: 0,
  };

  function toast(msg) {
    if (typeof root.showToast === 'function') root.showToast(msg);
  }

  function svg(dPaths, size = 15, sw = 2) {
    const inner = dPaths.map((d) => `<path d="${d}"/>`).join('');
    return `<svg class="ui-svg" width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="${sw}" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${inner}</svg>`;
  }

  async function waitForLib(checkFn, timeoutMs = 4000) {
    const start = Date.now();
    while (!checkFn()) {
      if (Date.now() - start > timeoutMs) return false;
      await new Promise((r) => setTimeout(r, 60));
    }
    return true;
  }

  function ensurePdfJsWorker() {
    if (typeof root.pdfjsLib !== 'undefined' && root.pdfjsLib.GlobalWorkerOptions) {
      if (!root.pdfjsLib.GlobalWorkerOptions.workerSrc) {
        root.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
      }
    }
  }

  function uint8ToBase64(bytes) {
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  }

  function base64ToUint8(b64) {
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function hexToRgb01(hex) {
    const h = String(hex || '#fde047').replace('#', '');
    const full = h.length === 3 ? h.split('').map((c) => c + c).join('') : h.padEnd(6, '0').slice(0, 6);
    const n = parseInt(full, 16);
    return {
      r: ((n >> 16) & 255) / 255,
      g: ((n >> 8) & 255) / 255,
      b: (n & 255) / 255,
    };
  }

  function parsePageRanges(spec, maxPage) {
    const out = new Set();
    String(spec || '')
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean)
      .forEach((part) => {
        const m = part.match(/^(\d+)\s*-\s*(\d+)$/);
        if (m) {
          let a = parseInt(m[1], 10);
          let b = parseInt(m[2], 10);
          if (a > b) [a, b] = [b, a];
          for (let i = Math.max(1, a); i <= Math.min(maxPage, b); i++) out.add(i);
        } else if (/^\d+$/.test(part)) {
          const n = parseInt(part, 10);
          if (n >= 1 && n <= maxPage) out.add(n);
        }
      });
    return Array.from(out).sort((a, b) => a - b);
  }

  function overlayRectToPdfPlacement(pageW, pageH, rotDeg, rx, ry, rw, rh) {
    const r = ((rotDeg % 360) + 360) % 360;
    if (r === 90) {
      return { x: ry * pageW, y: rx * pageH, width: rh * pageW, height: rw * pageH, rotateDeg: 90 };
    }
    if (r === 180) {
      return {
        x: (1 - rx) * pageW,
        y: ry * pageH,
        width: rw * pageW,
        height: rh * pageH,
        rotateDeg: 180,
      };
    }
    if (r === 270) {
      return {
        x: (1 - ry) * pageW,
        y: (1 - rx) * pageH,
        width: rh * pageW,
        height: rw * pageH,
        rotateDeg: 270,
      };
    }
    // 0 deg: top-left overlay -> bottom-left PDF coords
    return {
      x: rx * pageW,
      y: (1 - ry - rh) * pageH,
      width: rw * pageW,
      height: rh * pageH,
      rotateDeg: 0,
    };
  }

  /* ==================== UI BUILD ==================== */
  function buildMarkup() {
    return `
      <div class="pdf-workbench">
        <div class="pdf-toolbar">
          <div class="pdf-tb-group">
            <button type="button" class="pdf-tb-btn icon-only" id="pdfThumbToggleBtn" title="썸네일 패널 토글" onclick="NewtPdfStudio.toggleThumbnails()">
              ${svg(['M3 5h18', 'M3 12h18', 'M3 19h18'], 15)}
            </button>
            <button type="button" class="pdf-tb-btn icon-only" title="이전 페이지" onclick="NewtPdfStudio.stepPage(-1)">
              ${svg(['M15 18l-6-6 6-6'], 15)}
            </button>
            <span class="pdf-page-indicator">
              <input type="number" id="pdfPageInput" class="pdf-page-input" min="1" value="1" onchange="NewtPdfStudio.goToPage(this.value)" />
              <span>/ <span id="pdfPageTotal">0</span></span>
            </span>
            <button type="button" class="pdf-tb-btn icon-only" title="다음 페이지" onclick="NewtPdfStudio.stepPage(1)">
              ${svg(['M9 18l6-6-6-6'], 15)}
            </button>
          </div>

          <div class="pdf-tb-group">
            <button type="button" class="pdf-tb-btn active" data-pdf-tool="select" onclick="NewtPdfStudio.setTool('select')">선택</button>
            <button type="button" class="pdf-tb-btn" data-pdf-tool="text" onclick="NewtPdfStudio.setTool('text')">텍스트</button>
            <button type="button" class="pdf-tb-btn" data-pdf-tool="highlight" onclick="NewtPdfStudio.setTool('highlight')">형광펜</button>
            <button type="button" class="pdf-tb-btn" onclick="NewtPdfStudio.openSignatureModal()">서명</button>
            <button type="button" class="pdf-color-dot active" data-pdf-color="#fde047" style="background:#fde047;" title="노랑" onclick="NewtPdfStudio.setAnnotColor('#fde047')"></button>
            <button type="button" class="pdf-color-dot" data-pdf-color="#86efac" style="background:#86efac;" title="초록" onclick="NewtPdfStudio.setAnnotColor('#86efac')"></button>
            <button type="button" class="pdf-color-dot" data-pdf-color="#93c5fd" style="background:#93c5fd;" title="파랑" onclick="NewtPdfStudio.setAnnotColor('#93c5fd')"></button>
            <button type="button" class="pdf-color-dot" data-pdf-color="#fca5a5" style="background:#fca5a5;" title="빨강" onclick="NewtPdfStudio.setAnnotColor('#fca5a5')"></button>
          </div>

          <div class="pdf-tb-group">
            <div class="pdf-search-wrap">
              <input type="text" id="pdfSearchInput" class="pdf-search-input" placeholder="본문 검색" onkeydown="if(event.key==='Enter') NewtPdfStudio.searchText(this.value)" />
              <span id="pdfSearchCount" class="pdf-search-count"></span>
              <button type="button" class="pdf-tb-btn icon-only" style="width:22px;height:22px;border:none;" title="검색" onclick="NewtPdfStudio.searchText(document.getElementById('pdfSearchInput').value)">
                ${svg(['M11 19a8 8 0 1 0 0-16 8 8 0 0 0 0 16z', 'M21 21l-4.35-4.35'], 13)}
              </button>
            </div>
            <button type="button" class="pdf-tb-btn ai-accent" onclick="NewtPdfStudio.openAiModal()">AI 요약</button>
          </div>
        </div>

        <div class="pdf-main-split">
          <aside id="pdfThumbRail" class="pdf-thumb-rail${state.showThumbs ? '' : ' hidden-rail'}"></aside>

          <div id="pdfCanvasScroll" class="pdf-canvas-scroll">
            <div id="pdfEmptyWrap" class="pdf-empty-wrap">
              <div class="pdf-empty-card">
                <div class="pdf-empty-badge">PDF</div>
                <h2>NewtOffice PDF 스튜디오</h2>
                <p>PDF 열람 · 텍스트/형광펜/자필 서명 · 병합/분리/회전 · AI 요약 및 Word/Excel 표 추출까지 한 곳에서 처리합니다.</p>
                <div class="pdf-empty-actions">
                  <button type="button" class="pdf-action-primary" onclick="triggerGlobalFileOpen()">PDF 파일 열기</button>
                  <button type="button" class="pdf-action-secondary" onclick="NewtPdfStudio.createBlankPdf()">빈 PDF 만들기</button>
                  <button type="button" class="pdf-action-secondary" onclick="NewtPdfStudio.convertWordOrLastToPdf('word')">현재 Word → PDF</button>
                  <button type="button" class="pdf-action-secondary" onclick="NewtPdfStudio.convertWordOrLastToPdf('excel')">현재 Excel → PDF</button>
                </div>
              </div>
            </div>

            <div id="pdfPagesStack" class="pdf-pages-stack" style="display:none;"></div>
          </div>
        </div>

        <div class="pdf-mobile-bar">
          <button type="button" class="pdf-mob-btn" onclick="NewtPdfStudio.stepPage(-1)">
            ${svg(['M15 18l-6-6 6-6'], 16)}<span>이전</span>
          </button>
          <button type="button" class="pdf-mob-btn" onclick="NewtPdfStudio.toggleThumbnails()">
            ${svg(['M4 4h6v6H4z', 'M14 4h6v6h-6z', 'M4 14h6v6H4z', 'M14 14h6v6h-6z'], 15)}
            <span id="pdfMobPageLabel">0 / 0</span>
          </button>
          <button type="button" class="pdf-mob-btn" onclick="NewtPdfStudio.stepPage(1)">
            ${svg(['M9 18l6-6-6-6'], 16)}<span>다음</span>
          </button>
          <button type="button" class="pdf-mob-btn" data-pdf-mob-tool="text" onclick="NewtPdfStudio.setTool(NewtPdfStudio._getTool()==='text'?'select':'text')">
            ${svg(['M4 7V4h16v3', 'M12 4v16', 'M9 20h6'], 15)}<span>텍스트</span>
          </button>
          <button type="button" class="pdf-mob-btn" onclick="NewtPdfStudio.openSignatureModal()">
            ${svg(['M3 17c3.5-4 5-8 6-8s-.5 8 2.5 8 3-5 5-5 2.5 3 4.5 3'], 15)}<span>서명</span>
          </button>
          <button type="button" class="pdf-mob-btn ai" onclick="NewtPdfStudio.openAiModal()">
            ${svg(['M12 3l1.9 5.8L20 11l-6.1 2.2L12 19l-1.9-5.8L4 11l6.1-2.2z'], 15)}<span>AI</span>
          </button>
        </div>
      </div>

      <input type="file" id="pdfMergeInput" hidden accept=".pdf,application/pdf" multiple />
    `;
  }

  function ensureModals() {
    if (document.getElementById('pdfSignModal')) return;
    const signModal = document.createElement('div');
    signModal.id = 'pdfSignModal';
    signModal.className = 'pdf-modal-backdrop';
    signModal.innerHTML = `
      <div class="pdf-modal-card" role="dialog" aria-modal="true" aria-label="자필 서명 패드">
        <div class="pdf-modal-head">
          <h3>자필 서명 · 도장 배치</h3>
          <button type="button" class="pdf-modal-close" onclick="NewtPdfStudio.closeSignatureModal()" aria-label="닫기">×</button>
        </div>
        <div class="pdf-modal-body">
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;">
            <span style="font-size:12.5px;color:#475569;">마우스 또는 손가락으로 아래에 서명하세요.</span>
            <div style="display:flex;gap:6px;">
              <button type="button" class="pdf-color-dot active" data-sign-color="#111827" style="background:#111827;" onclick="NewtPdfStudio.setSignColor('#111827')"></button>
              <button type="button" class="pdf-color-dot" data-sign-color="#1d4ed8" style="background:#1d4ed8;" onclick="NewtPdfStudio.setSignColor('#1d4ed8')"></button>
              <button type="button" class="pdf-color-dot" data-sign-color="#c62828" style="background:#c62828;" onclick="NewtPdfStudio.setSignColor('#c62828')"></button>
            </div>
          </div>
          <canvas id="pdfSignCanvas" class="pdf-sign-canvas" width="840" height="360"></canvas>
        </div>
        <div class="pdf-modal-foot">
          <button type="button" class="pdf-action-secondary" onclick="NewtPdfStudio.clearSignature()">지우기</button>
          <button type="button" class="pdf-action-primary" onclick="NewtPdfStudio.applySignature()">현재 페이지에 배치</button>
        </div>
      </div>
    `;
    signModal.addEventListener('click', (e) => { if (e.target === signModal) closeSignatureModal(); });
    document.body.appendChild(signModal);

    const aiModal = document.createElement('div');
    aiModal.id = 'pdfAiModal';
    aiModal.className = 'pdf-modal-backdrop';
    aiModal.innerHTML = `
      <div class="pdf-modal-card" role="dialog" aria-modal="true" aria-label="PDF AI 요약 및 변환">
        <div class="pdf-modal-head">
          <h3>PDF AI 요약 · 질문 · 변환</h3>
          <button type="button" class="pdf-modal-close" onclick="NewtPdfStudio.closeAiModal()" aria-label="닫기">×</button>
        </div>
        <div class="pdf-modal-body">
          <div style="display:flex;gap:6px;align-items:center;justify-content:space-between;flex-wrap:wrap;">
            <div class="pdf-ai-chips">
              <button type="button" class="pdf-ai-chip" onclick="NewtPdfStudio.runPdfAi('summary')">핵심 3줄 요약</button>
              <button type="button" class="pdf-ai-chip" onclick="NewtPdfStudio.runPdfAi('ask', '주요 금액, 날짜, 핵심 수치를 표나 목록으로 정리해 주세요.')">금액·수치 정리</button>
              <button type="button" class="pdf-ai-chip" onclick="NewtPdfStudio.runPdfAi('ask', '문서의 실행 과제와 체크리스트를 정리해 주세요.')">체크리스트</button>
            </div>
            <div style="display:inline-flex;border:1px solid #cbd5e1;border-radius:8px;overflow:hidden;">
              <button type="button" id="pdfAiEngFast" class="pdf-tb-btn active" style="border:none;border-radius:0;height:26px;" onclick="NewtPdfStudio.setAiEngine('fast')">Flash</button>
              <button type="button" id="pdfAiEngAgy" class="pdf-tb-btn" style="border:none;border-radius:0;height:26px;" onclick="NewtPdfStudio.setAiEngine('agy')">AGY</button>
            </div>
          </div>
          <textarea id="pdfAiPromptInput" class="pdf-ai-textarea" placeholder="PDF 내용에 대해 자유롭게 질문하세요 (예: 총 견적 합계와 납기 조건은?)"></textarea>
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            <button type="button" class="pdf-action-primary" style="flex:1;height:36px;" onclick="NewtPdfStudio.runPdfAi('ask', document.getElementById('pdfAiPromptInput').value)">AI 질문하기</button>
            <button type="button" class="pdf-action-secondary" style="height:36px;" onclick="NewtPdfStudio.sendPdfToWord()">Word 추출</button>
            <button type="button" class="pdf-action-secondary" style="height:36px;" onclick="NewtPdfStudio.extractPdfTablesToExcel()">표 → Excel</button>
          </div>
          <div id="pdfAiReplyBox" class="pdf-ai-reply" style="display:none;"></div>
        </div>
      </div>
    `;
    aiModal.addEventListener('click', (e) => { if (e.target === aiModal) closeAiModal(); });
    document.body.appendChild(aiModal);

    bindSignaturePad();
  }

  let signDrawing = false;
  let signHasInk = false;
  function bindSignaturePad() {
    const canvas = document.getElementById('pdfSignCanvas');
    if (!canvas || canvas.dataset.bound === '1') return;
    canvas.dataset.bound = '1';
    const ctx = canvas.getContext('2d');
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.lineWidth = 6;

    const getPos = (e) => {
      const r = canvas.getBoundingClientRect();
      return {
        x: ((e.clientX - r.left) / r.width) * canvas.width,
        y: ((e.clientY - r.top) / r.height) * canvas.height,
      };
    };

    canvas.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      canvas.setPointerCapture?.(e.pointerId);
      signDrawing = true;
      signHasInk = true;
      ctx.strokeStyle = state.signColor;
      const p = getPos(e);
      ctx.beginPath();
      ctx.moveTo(p.x, p.y);
    });
    canvas.addEventListener('pointermove', (e) => {
      if (!signDrawing) return;
      e.preventDefault();
      const p = getPos(e);
      ctx.lineTo(p.x, p.y);
      ctx.stroke();
    });
    const end = () => { signDrawing = false; };
    canvas.addEventListener('pointerup', end);
    canvas.addEventListener('pointercancel', end);
  }

  function bindAnnotLayerEvents(layer, pageNum) {
    if (!layer || layer.dataset.bound === '1') return;
    layer.dataset.bound = '1';

    let drawStart = null;
    let draftEl = null;

    layer.addEventListener('pointerdown', (e) => {
      if (e.target !== layer) return;
      state.currentPage = pageNum;
      syncPageIndicators(false);
      if (state.tool === 'select') {
        state.selectedAnnotId = null;
        renderAnnotations(pageNum);
        return;
      }
      if (!state.pdfDoc) return;
      const rect = layer.getBoundingClientRect();
      const rx = Math.max(0, Math.min(0.92, (e.clientX - rect.left) / rect.width));
      const ry = Math.max(0, Math.min(0.94, (e.clientY - rect.top) / rect.height));

      if (state.tool === 'text') {
        const id = `ann_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
        state.annotations.push({
          id,
          page: pageNum,
          type: 'text',
          rx,
          ry,
          rw: 0.24,
          rh: 0.06,
          text: '텍스트 입력',
          color: state.textColor,
          fontSize: state.textSizePx,
        });
        state.selectedAnnotId = id;
        state.tool = 'select';
        updateToolUI();
        renderAnnotations(pageNum);
        updateStatusBar();
        setTimeout(() => {
          const el = layer.querySelector(`[data-annot-id="${id}"] .pdf-annot-text`);
          if (el) {
            el.focus();
            document.execCommand?.('selectAll', false, null);
          }
        }, 20);
        return;
      }

      if (state.tool === 'highlight') {
        e.preventDefault();
        layer.setPointerCapture?.(e.pointerId);
        drawStart = { rx, ry };
        draftEl = document.createElement('div');
        draftEl.className = 'pdf-annot-item pdf-annot-highlight';
        draftEl.style.background = state.annotColor;
        draftEl.style.opacity = '0.38';
        draftEl.style.left = `${rx * 100}%`;
        draftEl.style.top = `${ry * 100}%`;
        layer.appendChild(draftEl);
      }
    });

    layer.addEventListener('pointermove', (e) => {
      if (!drawStart || !draftEl) return;
      const rect = layer.getBoundingClientRect();
      const cx = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
      const cy = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
      const x = Math.min(drawStart.rx, cx);
      const y = Math.min(drawStart.ry, cy);
      const w = Math.abs(cx - drawStart.rx);
      const h = Math.abs(cy - drawStart.ry);
      draftEl.style.left = `${x * 100}%`;
      draftEl.style.top = `${y * 100}%`;
      draftEl.style.width = `${w * 100}%`;
      draftEl.style.height = `${h * 100}%`;
    });

    const finishDraw = (e) => {
      if (!drawStart || !draftEl) return;
      const rect = layer.getBoundingClientRect();
      const cx = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
      const cy = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
      const x = Math.min(drawStart.rx, cx);
      const y = Math.min(drawStart.ry, cy);
      const w = Math.max(0.04, Math.abs(cx - drawStart.rx));
      const h = Math.max(0.022, Math.abs(cy - drawStart.ry));
      draftEl.remove();
      draftEl = null;
      drawStart = null;
      const id = `ann_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
      state.annotations.push({
        id,
        page: pageNum,
        type: 'highlight',
        rx: x,
        ry: y,
        rw: Math.min(1 - x, w),
        rh: Math.min(1 - y, h),
        color: state.annotColor,
      });
      state.selectedAnnotId = id;
      renderAnnotations(pageNum);
      updateStatusBar();
    };
    layer.addEventListener('pointerup', finishDraw);
    layer.addEventListener('pointercancel', finishDraw);
  }

  /* ==================== INIT & LIFECYCLE ==================== */
  function init() {
    if (state.initialized) return;
    const host = document.getElementById('view-pdf');
    if (!host) return;
    host.innerHTML = buildMarkup();
    ensureModals();

    const mergeInput = document.getElementById('pdfMergeInput');
    if (mergeInput) {
      mergeInput.addEventListener('change', async (e) => {
        const files = Array.from(e.target.files || []);
        e.target.value = '';
        if (!files.length) return;
        for (const f of files) {
          const buf = await f.arrayBuffer();
          await mergePdfBytes(new Uint8Array(buf), f.name);
        }
      });
    }

    const scrollEl = document.getElementById('pdfCanvasScroll');
    if (scrollEl) {
      if (root.OfficePinchZoom && typeof root.OfficePinchZoom._bindContainer === 'function') {
        root.OfficePinchZoom._bindContainer(scrollEl);
      }
      scrollEl.addEventListener('scroll', scheduleScrollSpy, { passive: true });
    }

    window.addEventListener('resize', () => {
      if (state.pdfDoc && typeof currentMode !== 'undefined' && currentMode === 'pdf') {
        layoutAllPageHosts();
        scheduleVisiblePagesRender(120);
      }
    });

    state.initialized = true;
    updateToolUI();
  }

  function onEnterMode() {
    if (!state.initialized) init();
    const scrollEl = document.getElementById('pdfCanvasScroll');
    if (scrollEl && root.OfficePinchZoom && typeof root.OfficePinchZoom._bindContainer === 'function') {
      root.OfficePinchZoom._bindContainer(scrollEl);
    }
    updateStatusBar();
    if (state.pdfDoc) {
      requestAnimationFrame(() => {
        layoutAllPageHosts();
        renderVisiblePages();
      });
    }
  }

  function setExternalZoom(pct) {
    state.externalZoomPct = Math.max(40, Math.min(200, Number(pct) || 100));
    if (!state.pdfDoc) return;
    layoutAllPageHosts();
    scheduleVisiblePagesRender(110);
  }

  function syncPageIndicators(scrollThumbIntoView = false) {
    const pageInput = document.getElementById('pdfPageInput');
    const pageTotal = document.getElementById('pdfPageTotal');
    const mobLbl = document.getElementById('pdfMobPageLabel');
    if (pageInput) {
      pageInput.value = String(state.currentPage);
      pageInput.max = String(state.pageCount);
    }
    if (pageTotal) pageTotal.textContent = String(state.pageCount);
    if (mobLbl) mobLbl.textContent = `${state.currentPage} / ${state.pageCount}`;

    let activeThumb = null;
    document.querySelectorAll('.pdf-thumb-item').forEach((el) => {
      const isActive = Number(el.dataset.page) === state.currentPage;
      el.classList.toggle('active', isActive);
      if (isActive) activeThumb = el;
    });
    if (scrollThumbIntoView && activeThumb && state.showThumbs) {
      activeThumb.scrollIntoView({ block: 'nearest', behavior: 'auto' });
    }
    updateStatusBar();
  }

  function updateStatusBar() {
    if (typeof currentMode === 'undefined' || currentMode !== 'pdf') return;
    const ready = document.getElementById('statusReadyText');
    const ctx = document.getElementById('statusContextInfo');
    const met = document.getElementById('statusMetricsText');
    if (ready) ready.textContent = state.pdfDoc ? `페이지 ${state.currentPage} / ${state.pageCount}` : 'PDF 대기 중';
    if (ctx) ctx.textContent = 'PDF 스튜디오';
    if (met) met.textContent = state.annotations.length ? `미저장 주석 ${state.annotations.length}개` : '연속 스크롤 · 편집 · AI 지원';
  }

  function updateToolUI() {
    document.querySelectorAll('[data-pdf-tool]').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.pdfTool === state.tool);
    });
    document.querySelectorAll('[data-pdf-mob-tool]').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.pdfMobTool === state.tool);
    });
    document.querySelectorAll('.pdf-annot-layer').forEach((layer) => {
      layer.classList.remove('tool-text', 'tool-highlight');
      if (state.tool === 'text') layer.classList.add('tool-text');
      else if (state.tool === 'highlight') layer.classList.add('tool-highlight');
    });
  }

  /* ==================== LOAD / CONTINUOUS MULTI-PAGE RENDER ==================== */
  async function loadPdfFile(file) {
    if (!file) return;
    if (!state.initialized) init();
    const buf = await file.arrayBuffer();
    const baseName = file.name.replace(/\.[^/.]+$/, '');
    await loadPdfBytes(new Uint8Array(buf), baseName, true);
  }

  function teardownObserver() {
    if (state.observer) {
      state.observer.disconnect();
      state.observer = null;
    }
    (state.pageMeta || []).forEach((m) => {
      if (m && m.renderTask && typeof m.renderTask.cancel === 'function') {
        try { m.renderTask.cancel(); } catch (_) {}
      }
    });
  }

  async function loadPdfBytes(uint8Array, title, resetAnnots = true) {
    if (!state.initialized) init();
    const ok = await waitForLib(() => typeof root.pdfjsLib !== 'undefined', 5000);
    if (!ok) {
      toast('PDF 뷰어 엔진을 불러오지 못했습니다. 잠시 후 다시 시도해 주세요.');
      return;
    }
    ensurePdfJsWorker();
    teardownObserver();

    state.pdfBytes = uint8Array instanceof Uint8Array ? uint8Array : new Uint8Array(uint8Array);
    if (resetAnnots) state.annotations = [];
    state.selectedAnnotId = null;

    const loadTask = root.pdfjsLib.getDocument({ data: state.pdfBytes.slice() });
    state.pdfDoc = await loadTask.promise;
    state.pageCount = state.pdfDoc.numPages || 1;
    state.currentPage = resetAnnots ? 1 : Math.max(1, Math.min(state.pageCount, state.currentPage || 1));

    if (title) {
      const ti = document.getElementById('docTitleInput');
      if (ti) ti.value = title;
      try { localStorage.setItem('newt_office_doc_title_v3', title); } catch (_) {}
    }

    // Collect base dimensions for accurate scrollbars
    const firstPage = await state.pdfDoc.getPage(1);
    const vpFirst = firstPage.getViewport({ scale: 1 });
    state.lastPageSize = { w: vpFirst.width, h: vpFirst.height };

    state.pageMeta = [];
    const probeLimit = state.pageCount <= 30 ? state.pageCount : 1;
    for (let i = 1; i <= state.pageCount; i++) {
      let w = vpFirst.width;
      let h = vpFirst.height;
      if (i > 1 && i <= probeLimit) {
        try {
          const p = await state.pdfDoc.getPage(i);
          const vp = p.getViewport({ scale: 1 });
          w = vp.width;
          h = vp.height;
        } catch (_) {}
      }
      state.pageMeta.push({ pageNum: i, w, h, scale: 1, renderedScale: 0, renderTask: null });
    }

    const empty = document.getElementById('pdfEmptyWrap');
    const stack = document.getElementById('pdfPagesStack');
    if (empty) empty.style.display = 'none';
    if (stack) {
      stack.style.display = 'flex';
      buildPagesStackDOM(stack);
    }

    layoutAllPageHosts();
    setupIntersectionObserver();
    syncPageIndicators(false);
    updateToolUI();

    const target = state.currentPage;
    await renderPageCanvas(target);
    if (target + 1 <= state.pageCount) renderPageCanvas(target + 1);
    if (target > 1) {
      goToPage(target, false);
    } else {
      const sc = document.getElementById('pdfCanvasScroll');
      if (sc) sc.scrollTop = 0;
    }

    renderAnnotations();
    renderThumbnails();
  }

  function buildPagesStackDOM(stack) {
    stack.innerHTML = '';
    for (let i = 1; i <= state.pageCount; i++) {
      const wrap = document.createElement('div');
      wrap.className = 'pdf-page-wrap';
      wrap.dataset.page = String(i);

      const host = document.createElement('div');
      host.className = 'pdf-page-host';
      host.dataset.page = String(i);

      const canvas = document.createElement('canvas');
      canvas.className = 'pdf-page-canvas';
      if (i === 1) canvas.id = 'pdfMainCanvas';
      canvas.dataset.page = String(i);

      const layer = document.createElement('div');
      layer.className = 'pdf-annot-layer';
      layer.dataset.page = String(i);
      bindAnnotLayerEvents(layer, i);

      const pill = document.createElement('div');
      pill.className = 'pdf-page-footer-pill';
      pill.textContent = `${i} / ${state.pageCount}`;

      host.appendChild(canvas);
      host.appendChild(layer);
      wrap.appendChild(host);
      wrap.appendChild(pill);
      stack.appendChild(wrap);
    }
  }

  function getScaleForPage(meta) {
    const scrollEl = document.getElementById('pdfCanvasScroll');
    const availW = scrollEl
      ? Math.max(240, scrollEl.clientWidth - (window.innerWidth <= 768 ? 20 : 40))
      : 800;
    const fitScale = Math.min(1.6, availW / Math.max(1, meta.w));
    return Math.max(0.4, fitScale * (state.externalZoomPct / 100));
  }

  function layoutAllPageHosts() {
    if (!state.pdfDoc) return;
    state.pageMeta.forEach((meta) => {
      const host = document.querySelector(`.pdf-page-host[data-page="${meta.pageNum}"]`);
      if (!host) return;
      const scale = getScaleForPage(meta);
      meta.scale = scale;
      if (meta.pageNum === state.currentPage) {
        state.baseScale = scale;
      }
      host.style.width = `${Math.round(meta.w * scale)}px`;
      host.style.height = `${Math.round(meta.h * scale)}px`;
    });
    // Keep text annotation font-size proportional to zoom
    document.querySelectorAll('.pdf-annot-text').forEach((txt) => {
      const item = txt.closest('.pdf-annot-item');
      const layer = txt.closest('.pdf-annot-layer');
      const pNum = Number(layer?.dataset.page || state.currentPage);
      const ann = state.annotations.find((a) => a.id === item?.dataset.annotId);
      const meta = state.pageMeta[pNum - 1];
      if (ann && meta) {
        txt.style.fontSize = `${Math.max(11, Math.round((ann.fontSize || 15) * meta.scale))}px`;
      }
    });
  }

  function setupIntersectionObserver() {
    const scrollEl = document.getElementById('pdfCanvasScroll');
    if (!scrollEl || typeof IntersectionObserver === 'undefined') return;
    state.observer = new IntersectionObserver((entries) => {
      entries.forEach((entry) => {
        if (!entry.isIntersecting) return;
        const pNum = Number(entry.target.dataset.page);
        if (!pNum) return;
        const meta = state.pageMeta[pNum - 1];
        if (!meta) return;
        if (Math.abs((meta.renderedScale || 0) - meta.scale) > 0.04) {
          renderPageCanvas(pNum);
        }
      });
    }, {
      root: scrollEl,
      rootMargin: '500px 0px',
      threshold: 0.01,
    });
    document.querySelectorAll('.pdf-page-host').forEach((host) => {
      state.observer.observe(host);
    });
  }

  async function renderPageCanvas(pageNum) {
    if (!state.pdfDoc) return;
    const meta = state.pageMeta[pageNum - 1];
    if (!meta) return;
    const canvas = document.querySelector(`.pdf-page-canvas[data-page="${pageNum}"]`);
    const host = document.querySelector(`.pdf-page-host[data-page="${pageNum}"]`);
    if (!canvas || !host) return;

    if (meta.renderTask && typeof meta.renderTask.cancel === 'function') {
      try { meta.renderTask.cancel(); } catch (_) {}
      meta.renderTask = null;
    }

    const page = await state.pdfDoc.getPage(pageNum);
    const vp1 = page.getViewport({ scale: 1 });
    if (Math.abs(vp1.width - meta.w) > 1 || Math.abs(vp1.height - meta.h) > 1) {
      meta.w = vp1.width;
      meta.h = vp1.height;
      meta.scale = getScaleForPage(meta);
      host.style.width = `${Math.round(meta.w * meta.scale)}px`;
      host.style.height = `${Math.round(meta.h * meta.scale)}px`;
    }

    const scale = meta.scale || getScaleForPage(meta);
    const dpr = Math.min(2.5, window.devicePixelRatio || 1);
    const renderVp = page.getViewport({ scale: scale * dpr });

    const nextW = Math.round(renderVp.width);
    const nextH = Math.round(renderVp.height);
    if (canvas.width !== nextW || canvas.height !== nextH) {
      canvas.width = nextW;
      canvas.height = nextH;
    }

    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    const task = page.render({ canvasContext: ctx, viewport: renderVp });
    meta.renderTask = task;
    try {
      await task.promise;
      if (meta.renderTask === task) {
        meta.renderedScale = scale;
        meta.renderTask = null;
      }
    } catch (err) {
      if (err?.name !== 'RenderingCancelledException') {
        console.warn('PDF render error on page', pageNum, err);
      }
    }
  }

  function renderVisiblePages() {
    const scrollEl = document.getElementById('pdfCanvasScroll');
    if (!scrollEl || !state.pdfDoc) return;
    const viewTop = scrollEl.scrollTop - 450;
    const viewBot = scrollEl.scrollTop + scrollEl.clientHeight + 450;
    state.pageMeta.forEach((meta) => {
      const wrap = document.querySelector(`.pdf-page-wrap[data-page="${meta.pageNum}"]`);
      if (!wrap) return;
      const top = wrap.offsetTop;
      const bot = top + wrap.offsetHeight;
      if (bot >= viewTop && top <= viewBot) {
        if (Math.abs((meta.renderedScale || 0) - meta.scale) > 0.04) {
          renderPageCanvas(meta.pageNum);
        }
      }
    });
  }

  function scheduleVisiblePagesRender(delayMs = 110) {
    clearTimeout(state.zoomRenderTimer);
    state.zoomRenderTimer = setTimeout(() => {
      renderVisiblePages();
    }, delayMs);
  }

  function scheduleScrollSpy() {
    if (state.scrollSpyRaf) return;
    state.scrollSpyRaf = requestAnimationFrame(() => {
      state.scrollSpyRaf = 0;
      if (!state.pdfDoc || Date.now() < state.suppressScrollSpyUntil) return;
      const scrollEl = document.getElementById('pdfCanvasScroll');
      if (!scrollEl) return;
      const midY = scrollEl.scrollTop + scrollEl.clientHeight * 0.42;
      let bestPage = state.currentPage;
      let bestDist = Infinity;
      const wraps = scrollEl.querySelectorAll('.pdf-page-wrap');
      wraps.forEach((wrap) => {
        const pNum = Number(wrap.dataset.page);
        const top = wrap.offsetTop;
        const bot = top + wrap.offsetHeight;
        if (midY >= top && midY <= bot) {
          bestPage = pNum;
          bestDist = 0;
        } else {
          const dist = Math.min(Math.abs(midY - top), Math.abs(midY - bot));
          if (dist < bestDist) {
            bestDist = dist;
            bestPage = pNum;
          }
        }
      });
      if (bestPage !== state.currentPage) {
        state.currentPage = bestPage;
        const meta = state.pageMeta[bestPage - 1];
        if (meta) state.baseScale = meta.scale;
        syncPageIndicators(true);
      }
    });
  }

  async function createBlankPdf() {
    const ok = await waitForLib(() => typeof root.PDFLib !== 'undefined', 5000);
    if (!ok) {
      toast('PDF 편집 엔진을 불러오지 못했습니다.');
      return;
    }
    const doc = await root.PDFLib.PDFDocument.create();
    doc.addPage([595.28, 841.89]); // A4 portrait
    const bytes = await doc.save();
    await loadPdfBytes(bytes, '새_PDF_문서', true);
    toast('새 빈 A4 PDF가 생성되었습니다.');
  }

  async function renderCurrentPage() {
    if (!state.pdfDoc) return;
    layoutAllPageHosts();
    await renderPageCanvas(state.currentPage);
    renderAnnotations();
    syncPageIndicators(false);
  }

  async function renderThumbnails() {
    const rail = document.getElementById('pdfThumbRail');
    if (!rail || !state.pdfDoc) return;
    rail.innerHTML = '';
    const limit = Math.min(state.pageCount, 40);
    for (let i = 1; i <= limit; i++) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `pdf-thumb-item${i === state.currentPage ? ' active' : ''}`;
      btn.dataset.page = String(i);
      const cvs = document.createElement('canvas');
      const num = document.createElement('span');
      num.className = 'pdf-thumb-num';
      num.textContent = String(i);
      btn.appendChild(cvs);
      btn.appendChild(num);
      btn.addEventListener('click', () => {
        goToPage(i);
        if (window.innerWidth <= 768) toggleThumbnails(false);
      });
      rail.appendChild(btn);

      try {
        const page = await state.pdfDoc.getPage(i);
        const vp = page.getViewport({ scale: 0.24 });
        cvs.width = Math.round(vp.width);
        cvs.height = Math.round(vp.height);
        await page.render({ canvasContext: cvs.getContext('2d'), viewport: vp }).promise;
      } catch (_) {}
    }
  }

  function renderAnnotations(onlyPage = null) {
    const layers = onlyPage
      ? document.querySelectorAll(`.pdf-annot-layer[data-page="${onlyPage}"]`)
      : document.querySelectorAll('.pdf-annot-layer');

    layers.forEach((layer) => {
      const pNum = Number(layer.dataset.page || state.currentPage);
      const meta = state.pageMeta[pNum - 1];
      const pageScale = meta ? meta.scale : state.baseScale;
      layer.innerHTML = '';
      const pageAnnots = state.annotations.filter((a) => a.page === pNum);

      pageAnnots.forEach((ann) => {
        const item = document.createElement('div');
        item.dataset.annotId = ann.id;
        item.className = `pdf-annot-item${ann.id === state.selectedAnnotId ? ' selected' : ''}`;
        item.style.left = `${ann.rx * 100}%`;
        item.style.top = `${ann.ry * 100}%`;
        if (ann.type !== 'text') {
          item.style.width = `${ann.rw * 100}%`;
          item.style.height = `${ann.rh * 100}%`;
        }

        if (ann.type === 'highlight') {
          item.classList.add('pdf-annot-highlight');
          item.style.background = ann.color || '#fde047';
          item.style.opacity = '0.38';
        } else if (ann.type === 'signature') {
          item.classList.add('pdf-annot-signature');
          const img = document.createElement('img');
          img.src = ann.dataUrl;
          img.alt = '서명';
          item.appendChild(img);
        } else if (ann.type === 'text') {
          const txt = document.createElement('div');
          txt.className = 'pdf-annot-text';
          txt.contentEditable = 'true';
          txt.textContent = ann.text || '';
          txt.style.color = ann.color || '#111827';
          txt.style.fontSize = `${Math.max(11, Math.round((ann.fontSize || 15) * pageScale))}px`;
          txt.addEventListener('input', () => { ann.text = txt.innerText; });
          txt.addEventListener('pointerdown', (e) => {
            state.currentPage = pNum;
            state.selectedAnnotId = ann.id;
            item.classList.add('selected');
            e.stopPropagation();
          });
          item.appendChild(txt);
        }

        const del = document.createElement('button');
        del.type = 'button';
        del.className = 'pdf-annot-del-btn';
        del.textContent = '×';
        del.title = '삭제';
        del.addEventListener('pointerdown', (e) => {
          e.stopPropagation();
          state.annotations = state.annotations.filter((x) => x.id !== ann.id);
          state.selectedAnnotId = null;
          renderAnnotations(pNum);
          updateStatusBar();
        });
        item.appendChild(del);

        if (ann.type === 'signature' || ann.type === 'highlight') {
          const rz = document.createElement('div');
          rz.className = 'pdf-annot-resize';
          rz.addEventListener('pointerdown', (e) => {
            e.stopPropagation();
            e.preventDefault();
            rz.setPointerCapture?.(e.pointerId);
            const lRect = layer.getBoundingClientRect();
            const sx = e.clientX;
            const sy = e.clientY;
            const sw = ann.rw;
            const sh = ann.rh;
            const move = (me) => {
              ann.rw = Math.max(0.04, Math.min(1 - ann.rx, sw + (me.clientX - sx) / lRect.width));
              ann.rh = Math.max(0.025, Math.min(1 - ann.ry, sh + (me.clientY - sy) / lRect.height));
              item.style.width = `${ann.rw * 100}%`;
              item.style.height = `${ann.rh * 100}%`;
            };
            const up = () => {
              window.removeEventListener('pointermove', move);
              window.removeEventListener('pointerup', up);
            };
            window.addEventListener('pointermove', move);
            window.addEventListener('pointerup', up);
          });
          item.appendChild(rz);
        }

        // Drag to move
        item.addEventListener('pointerdown', (e) => {
          if (e.target === del || e.target.classList.contains('pdf-annot-resize')) return;
          state.currentPage = pNum;
          state.selectedAnnotId = ann.id;
          document.querySelectorAll('.pdf-annot-item.selected').forEach((n) => n.classList.remove('selected'));
          item.classList.add('selected');
          if (ann.type === 'text' && e.target.classList.contains('pdf-annot-text')) return;
          e.stopPropagation();
          const lRect = layer.getBoundingClientRect();
          const sx = e.clientX;
          const sy = e.clientY;
          const ox = ann.rx;
          const oy = ann.ry;
          const move = (me) => {
            ann.rx = Math.max(0, Math.min(0.95, ox + (me.clientX - sx) / lRect.width));
            ann.ry = Math.max(0, Math.min(0.95, oy + (me.clientY - sy) / lRect.height));
            item.style.left = `${ann.rx * 100}%`;
            item.style.top = `${ann.ry * 100}%`;
          };
          const up = () => {
            window.removeEventListener('pointermove', move);
            window.removeEventListener('pointerup', up);
          };
          window.addEventListener('pointermove', move);
          window.addEventListener('pointerup', up);
        });

        layer.appendChild(item);
      });
    });
  }

  /* ==================== NAVIGATION, SEARCH & TOOLS ==================== */
  function goToPage(num, smooth = true) {
    if (!state.pdfDoc) return;
    const n = Math.max(1, Math.min(state.pageCount, parseInt(num, 10) || 1));
    state.currentPage = n;
    state.selectedAnnotId = null;
    const scrollEl = document.getElementById('pdfCanvasScroll');
    const wrap = document.querySelector(`.pdf-page-wrap[data-page="${n}"]`);
    if (scrollEl && wrap) {
      state.suppressScrollSpyUntil = Date.now() + (smooth ? 550 : 120);
      scrollEl.scrollTo({
        top: Math.max(0, wrap.offsetTop - 12),
        behavior: smooth ? 'smooth' : 'auto',
      });
    }
    syncPageIndicators(true);
    renderPageCanvas(n);
    if (n + 1 <= state.pageCount) renderPageCanvas(n + 1);
  }

  function stepPage(delta) {
    goToPage(state.currentPage + delta);
  }

  function toggleThumbnails(force) {
    state.showThumbs = typeof force === 'boolean' ? force : !state.showThumbs;
    const rail = document.getElementById('pdfThumbRail');
    if (rail) rail.classList.toggle('hidden-rail', !state.showThumbs);
    if (state.pdfDoc) setTimeout(() => {
      layoutAllPageHosts();
      scheduleVisiblePagesRender(60);
    }, 30);
  }

  function setTool(toolName) {
    state.tool = ['select', 'text', 'highlight'].includes(toolName) ? toolName : 'select';
    updateToolUI();
    if (state.tool === 'text') toast('페이지 위를 탭해 텍스트를 추가하세요.');
    else if (state.tool === 'highlight') toast('영역을 드래그해 형광펜을 칠하세요.');
  }

  function setAnnotColor(hex) {
    state.annotColor = hex;
    state.textColor = hex === '#fde047' ? '#111827' : hex;
    document.querySelectorAll('[data-pdf-color]').forEach((b) => {
      b.classList.toggle('active', b.dataset.pdfColor === hex);
    });
  }

  function undoAnnotation() {
    const idx = [...state.annotations].reverse().findIndex((a) => a.page === state.currentPage);
    if (idx === -1) {
      toast('현재 페이지에 취소할 주석이 없습니다.');
      return;
    }
    const realIdx = state.annotations.length - 1 - idx;
    state.annotations.splice(realIdx, 1);
    state.selectedAnnotId = null;
    renderAnnotations();
    updateStatusBar();
  }

  function clearPageAnnotations() {
    state.annotations = state.annotations.filter((a) => a.page !== state.currentPage);
    state.selectedAnnotId = null;
    renderAnnotations();
    updateStatusBar();
    toast('현재 페이지 주석을 지웠습니다.');
  }

  async function searchText(query) {
    if (!state.pdfDoc) return;
    const q = String(query || '').trim().toLowerCase();
    const countEl = document.getElementById('pdfSearchCount');
    if (!q) {
      state.searchQuery = '';
      state.searchMatches = [];
      if (countEl) countEl.textContent = '';
      return;
    }
    if (q === state.searchQuery && state.searchMatches.length > 0) {
      state.searchIdx = (state.searchIdx + 1) % state.searchMatches.length;
      const m = state.searchMatches[state.searchIdx];
      goToPage(m.page);
      if (countEl) countEl.textContent = `${state.searchIdx + 1}/${state.searchMatches.length}`;
      return;
    }
    state.searchQuery = q;
    state.searchMatches = [];
    for (let i = 1; i <= state.pageCount; i++) {
      const page = await state.pdfDoc.getPage(i);
      const tc = await page.getTextContent();
      const str = tc.items.map((it) => it.str || '').join(' ').toLowerCase();
      if (str.includes(q)) state.searchMatches.push({ page: i });
    }
    state.searchIdx = 0;
    if (state.searchMatches.length === 0) {
      if (countEl) countEl.textContent = '0건';
      toast(`'${query}' 검색 결과가 없습니다.`);
    } else {
      goToPage(state.searchMatches[0].page);
      if (countEl) countEl.textContent = `1/${state.searchMatches.length}`;
    }
  }

  /* ==================== SIGNATURE PAD ==================== */
  function openSignatureModal() {
    if (!state.pdfDoc) {
      toast('먼저 PDF 파일을 열어주세요.');
      return;
    }
    ensureModals();
    document.getElementById('pdfSignModal')?.classList.add('open');
  }

  function closeSignatureModal() {
    document.getElementById('pdfSignModal')?.classList.remove('open');
  }

  function setSignColor(hex) {
    state.signColor = hex;
    document.querySelectorAll('[data-sign-color]').forEach((b) => {
      b.classList.toggle('active', b.dataset.signColor === hex);
    });
  }

  function clearSignature() {
    const cvs = document.getElementById('pdfSignCanvas');
    if (!cvs) return;
    cvs.getContext('2d').clearRect(0, 0, cvs.width, cvs.height);
    signHasInk = false;
  }

  function applySignature() {
    const cvs = document.getElementById('pdfSignCanvas');
    if (!cvs || !signHasInk) {
      toast('먼저 서명을 그려주세요.');
      return;
    }
    const dataUrl = cvs.toDataURL('image/png');
    const id = `ann_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    state.annotations.push({
      id,
      page: state.currentPage,
      type: 'signature',
      rx: 0.62,
      ry: 0.78,
      rw: 0.28,
      rh: 0.11,
      dataUrl,
    });
    state.selectedAnnotId = id;
    state.tool = 'select';
    updateToolUI();
    closeSignatureModal();
    renderAnnotations();
    updateStatusBar();
    toast('서명이 배치되었습니다. 드래그해 위치와 크기를 조정하세요.');
  }

  /* ==================== ANNOTATION BAKING (pdf-lib) ==================== */
  function renderTextStampPng(text, color, fontSizePx) {
    const lines = String(text || '').split('\n');
    const dpr = 3;
    const fpx = Math.max(12, fontSizePx || 15);
    const probe = document.createElement('canvas').getContext('2d');
    probe.font = `600 ${fpx * dpr}px "Malgun Gothic", "Noto Sans CJK KR", sans-serif`;
    let maxW = 60 * dpr;
    lines.forEach((ln) => {
      maxW = Math.max(maxW, probe.measureText(ln || ' ').width + 18 * dpr);
    });
    const lineH = Math.round(fpx * 1.42 * dpr);
    const c = document.createElement('canvas');
    c.width = Math.ceil(maxW);
    c.height = Math.max(lineH + 8 * dpr, lines.length * lineH + 10 * dpr);
    const ctx = c.getContext('2d');
    ctx.font = `600 ${fpx * dpr}px "Malgun Gothic", "Noto Sans CJK KR", sans-serif`;
    ctx.textBaseline = 'top';
    ctx.fillStyle = color || '#111827';
    lines.forEach((ln, idx) => {
      ctx.fillText(ln, 6 * dpr, 4 * dpr + idx * lineH);
    });
    return {
      dataUrl: c.toDataURL('image/png'),
      wPt: c.width / dpr,
      hPt: c.height / dpr,
    };
  }

  async function getBakedPdfBytes(clearAfter = false) {
    if (!state.pdfBytes) return null;
    if (state.annotations.length === 0) return state.pdfBytes;

    const ok = await waitForLib(() => typeof root.PDFLib !== 'undefined', 5000);
    if (!ok) return state.pdfBytes;

    const { PDFDocument, rgb, degrees } = root.PDFLib;
    const doc = await PDFDocument.load(state.pdfBytes);
    const pages = doc.getPages();

    for (const ann of state.annotations) {
      const pIdx = ann.page - 1;
      if (pIdx < 0 || pIdx >= pages.length) continue;
      const page = pages[pIdx];
      const { width: pw, height: ph } = page.getSize();
      const rot = page.getRotation().angle || 0;

      if (ann.type === 'highlight') {
        const pl = overlayRectToPdfPlacement(pw, ph, rot, ann.rx, ann.ry, ann.rw, ann.rh);
        const col = hexToRgb01(ann.color || '#fde047');
        page.drawRectangle({
          x: pl.x,
          y: pl.y,
          width: pl.width,
          height: pl.height,
          color: rgb(col.r, col.g, col.b),
          opacity: 0.34,
          rotate: pl.rotateDeg ? degrees(pl.rotateDeg) : undefined,
        });
      } else if (ann.type === 'signature' && ann.dataUrl) {
        const imgBytes = base64ToUint8(ann.dataUrl.split(',')[1]);
        const embedded = await doc.embedPng(imgBytes);
        const pl = overlayRectToPdfPlacement(pw, ph, rot, ann.rx, ann.ry, ann.rw, ann.rh);
        page.drawImage(embedded, {
          x: pl.x,
          y: pl.y,
          width: pl.width,
          height: pl.height,
          rotate: pl.rotateDeg ? degrees(pl.rotateDeg) : undefined,
        });
      } else if (ann.type === 'text' && (ann.text || '').trim()) {
        const stamp = renderTextStampPng(ann.text, ann.color || '#111827', ann.fontSize || 15);
        const imgBytes = base64ToUint8(stamp.dataUrl.split(',')[1]);
        const embedded = await doc.embedPng(imgBytes);
        const rw = Math.min(1 - ann.rx, stamp.wPt / Math.max(1, pw));
        const rh = Math.min(1 - ann.ry, stamp.hPt / Math.max(1, ph));
        const pl = overlayRectToPdfPlacement(pw, ph, rot, ann.rx, ann.ry, rw, rh);
        page.drawImage(embedded, {
          x: pl.x,
          y: pl.y,
          width: pl.width,
          height: pl.height,
          rotate: pl.rotateDeg ? degrees(pl.rotateDeg) : undefined,
        });
      }
    }

    const baked = await doc.save();
    if (clearAfter) {
      state.pdfBytes = baked;
      state.annotations = [];
      state.selectedAnnotId = null;
      await loadPdfBytes(baked, null, false);
    }
    return baked;
  }

  async function getBakedPdfBase64() {
    const bytes = await getBakedPdfBytes(true);
    if (!bytes) return null;
    return uint8ToBase64(bytes);
  }

  async function downloadPdf() {
    if (!state.pdfBytes) {
      toast('먼저 PDF 파일을 열어주세요.');
      return;
    }
    const bytes = await getBakedPdfBytes(true);
    const title = typeof root.getCleanDocTitle === 'function' ? root.getCleanDocTitle() : 'document';
    const blob = new Blob([bytes], { type: 'application/pdf' });
    if (typeof root.triggerBlobDownload === 'function') {
      root.triggerBlobDownload(blob, `${title}.pdf`);
    }
    toast(`'${title}.pdf' 저장 완료!`);
  }

  /* ==================== PAGE OPERATIONS (pdf-lib) ==================== */
  function triggerMergePdf() {
    if (!state.pdfBytes) {
      toast('먼저 기준 PDF 파일을 열어주세요.');
      return;
    }
    document.getElementById('pdfMergeInput')?.click();
  }

  async function mergePdfBytes(otherBytes, label = '병합 PDF') {
    const ok = await waitForLib(() => typeof root.PDFLib !== 'undefined', 5000);
    if (!ok) return;
    const baseBytes = await getBakedPdfBytes(false);
    const { PDFDocument } = root.PDFLib;
    const dst = await PDFDocument.load(baseBytes);
    const src = await PDFDocument.load(otherBytes);
    const copied = await dst.copyPages(src, src.getPageIndices());
    copied.forEach((p) => dst.addPage(p));
    const merged = await dst.save();
    state.annotations = [];
    await loadPdfBytes(merged, null, false);
    toast(`'${label}' (${copied.length}쪽) 병합 완료!`);
  }

  async function extractPagesPrompt() {
    if (!state.pdfBytes) return;
    const spec = prompt(`추출할 페이지 범위를 입력하세요 (예: 1-2, 4 / 전체 ${state.pageCount}쪽):`, `${state.currentPage}`);
    if (!spec) return;
    const picks = parsePageRanges(spec, state.pageCount);
    if (!picks.length) {
      toast('올바른 페이지 범위를 입력해 주세요.');
      return;
    }
    const baseBytes = await getBakedPdfBytes(false);
    const { PDFDocument } = root.PDFLib;
    const src = await PDFDocument.load(baseBytes);
    const dst = await PDFDocument.create();
    const copied = await dst.copyPages(src, picks.map((p) => p - 1));
    copied.forEach((p) => dst.addPage(p));
    const outBytes = await dst.save();
    const title = (typeof root.getCleanDocTitle === 'function' ? root.getCleanDocTitle() : 'document') + '_추출';
    if (typeof root.triggerBlobDownload === 'function') {
      root.triggerBlobDownload(new Blob([outBytes], { type: 'application/pdf' }), `${title}.pdf`);
    }
    toast(`${picks.length}페이지 추출 완료 ('${title}.pdf')`);
  }

  async function rotateCurrentPage() {
    if (!state.pdfBytes) return;
    const baseBytes = await getBakedPdfBytes(false);
    const { PDFDocument, degrees } = root.PDFLib;
    const doc = await PDFDocument.load(baseBytes);
    const page = doc.getPage(state.currentPage - 1);
    const nextAngle = ((page.getRotation().angle || 0) + 90) % 360;
    page.setRotation(degrees(nextAngle));
    const out = await doc.save();
    state.annotations = [];
    await loadPdfBytes(out, null, false);
    toast(`현재 페이지를 ${nextAngle}°로 회전했습니다.`);
  }

  async function moveCurrentPage(delta) {
    if (!state.pdfBytes || state.pageCount < 2) return;
    const targetIdx = state.currentPage - 1 + delta;
    if (targetIdx < 0 || targetIdx >= state.pageCount) return;
    const baseBytes = await getBakedPdfBytes(false);
    const { PDFDocument } = root.PDFLib;
    const src = await PDFDocument.load(baseBytes);
    const dst = await PDFDocument.create();
    const order = src.getPageIndices();
    const [moved] = order.splice(state.currentPage - 1, 1);
    order.splice(targetIdx, 0, moved);
    const copied = await dst.copyPages(src, order);
    copied.forEach((p) => dst.addPage(p));
    const out = await dst.save();
    state.annotations = [];
    state.currentPage = targetIdx + 1;
    await loadPdfBytes(out, null, false);
    toast(`페이지를 ${state.currentPage}쪽으로 이동했습니다.`);
  }

  async function deleteCurrentPage() {
    if (!state.pdfBytes) return;
    if (state.pageCount <= 1) {
      toast('최소 1페이지는 남겨두어야 합니다.');
      return;
    }
    if (!confirm(`${state.currentPage}페이지를 삭제할까요?`)) return;
    const baseBytes = await getBakedPdfBytes(false);
    const { PDFDocument } = root.PDFLib;
    const doc = await PDFDocument.load(baseBytes);
    doc.removePage(state.currentPage - 1);
    const out = await doc.save();
    state.annotations = [];
    state.currentPage = Math.max(1, Math.min(state.currentPage, state.pageCount - 1));
    await loadPdfBytes(out, null, false);
    toast('현재 페이지를 삭제했습니다.');
  }

  /* ==================== OFFICE -> PDF EXPORT (WeasyPrint) ==================== */
  function buildOfficePayload(modeOverride) {
    const mode = modeOverride || (typeof currentMode !== 'undefined' ? currentMode : 'word');
    const title = (document.getElementById('docTitleInput')?.value || 'NewtOffice').trim() || 'NewtOffice';
    let wordHtml = typeof root.getCleanWordHtml === 'function'
      ? root.getCleanWordHtml()
      : (document.getElementById('wordPageEditor')?.innerHTML || '');
    if (mode === 'draft' && root.NewtDraftPlanner && typeof root.NewtDraftPlanner.buildExportDocumentBody === 'function') {
      wordHtml = root.NewtDraftPlanner.buildExportDocumentBody('both');
    }
    return {
      title,
      mode: mode === 'pdf' ? 'word' : mode,
      excel_sheets: typeof excelSheets !== 'undefined' ? excelSheets : [],
      word_html: wordHtml,
      ppt_deck: typeof pptDeck !== 'undefined' ? pptDeck : [],
    };
  }

  async function exportCurrentOfficeAsPdf(saveToVault = false, modeOverride = null) {
    if (!root.OfficeHubAPI) {
      toast('홈서버 API를 불러오지 못했습니다.');
      return null;
    }
    const payload = buildOfficePayload(modeOverride);
    payload.save_to_vault = Boolean(saveToVault);
    toast('PDF 변환 중...');
    try {
      const res = await root.OfficeHubAPI.apiFetch('/api/office/export-pdf', {
        method: 'POST',
        body: JSON.stringify(payload),
      });
      if (!res.ok) {
        const err = await res.json().catch(() => ({}));
        throw new Error(err.detail || `HTTP ${res.status}`);
      }
      if (saveToVault) {
        const data = await res.json();
        toast(`개인 클라우드 PDF 저장 완료 (${data.file?.name || 'document.pdf'})`);
        return data.file;
      }
      const blob = await res.blob();
      const fname = `${payload.title}.pdf`;
      if (typeof root.triggerBlobDownload === 'function') {
        root.triggerBlobDownload(blob, fname);
      }
      toast(`'${fname}' 다운로드 완료!`);
      return blob;
    } catch (err) {
      toast(`PDF 변환 실패: ${err.message}`);
      return null;
    }
  }

  async function convertWordOrLastToPdf(modeOverride) {
    const blob = await exportCurrentOfficeAsPdf(false, modeOverride);
    if (!blob) return;
    const title = (document.getElementById('docTitleInput')?.value || '문서').trim();
    const arr = new Uint8Array(await blob.arrayBuffer());
    if (typeof root.switchOfficeMode === 'function') root.switchOfficeMode('pdf');
    await loadPdfBytes(arr, title, true);
  }

  /* ==================== PDF -> WORD / EXCEL / AI (PyMuPDF) ==================== */
  async function callPdfExtract(target, prompt = '') {
    if (!state.pdfBytes) {
      toast('먼저 PDF 파일을 열어주세요.');
      return null;
    }
    const b64 = await getBakedPdfBase64();
    const title = (document.getElementById('docTitleInput')?.value || 'PDF 문서').trim();
    const res = await root.OfficeHubAPI.apiFetch('/api/office/pdf-extract', {
      method: 'POST',
      body: JSON.stringify({
        pdf_base64: b64,
        title,
        target,
        prompt,
        engine: state.aiEngine,
      }),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.detail || `HTTP ${res.status}`);
    return data;
  }

  function openAiModal() {
    if (!state.pdfBytes) {
      toast('먼저 PDF 파일을 열어주세요.');
      return;
    }
    ensureModals();
    document.getElementById('pdfAiModal')?.classList.add('open');
  }

  function closeAiModal() {
    document.getElementById('pdfAiModal')?.classList.remove('open');
  }

  function setAiEngine(eng) {
    state.aiEngine = eng === 'agy' ? 'agy' : 'fast';
    document.getElementById('pdfAiEngFast')?.classList.toggle('active', state.aiEngine === 'fast');
    document.getElementById('pdfAiEngAgy')?.classList.toggle('active', state.aiEngine === 'agy');
  }

  async function runPdfAi(target, prompt = '') {
    const box = document.getElementById('pdfAiReplyBox');
    if (box) {
      box.style.display = 'block';
      box.textContent = 'PDF 내용을 분석 중입니다...';
    }
    try {
      const data = await callPdfExtract(target, prompt);
      if (box && data) {
        box.textContent = data.reply || '응답이 비어 있습니다.';
      }
    } catch (err) {
      if (box) box.textContent = `분석 오류: ${err.message}`;
    }
  }

  async function sendPdfToWord() {
    toast('PDF 텍스트·표를 Word로 추출 중...');
    try {
      const data = await callPdfExtract('word');
      if (!data || !data.html) return;
      const ed = document.getElementById('wordPageEditor');
      if (ed) ed.innerHTML = data.html;
      closeAiModal();
      if (typeof root.saveWordState === 'function') root.saveWordState();
      if (typeof root.switchOfficeMode === 'function') root.switchOfficeMode('word');
      if (typeof root.updateWordCounters === 'function') root.updateWordCounters();
      toast(`Word 변환 완료 (${data.page_count}쪽, 표 ${data.table_count || 0}개)`);
    } catch (err) {
      toast(`Word 변환 실패: ${err.message}`);
    }
  }

  async function extractPdfTablesToExcel() {
    toast('PDF 표를 Excel 시트로 추출 중...');
    try {
      const prompt = document.getElementById('pdfAiPromptInput')?.value || '';
      const data = await callPdfExtract('excel', prompt);
      if (!data || !Array.isArray(data.sheets) || !data.sheets.length) return;
      if (typeof excelSheets !== 'undefined') {
        excelSheets = data.sheets;
        activeSheetIdx = 0;
        selectedRow = 0;
        selectedCol = 0;
      }
      closeAiModal();
      if (typeof root.invalidateHyperFormulaCache === 'function') root.invalidateHyperFormulaCache();
      if (typeof root.saveExcelState === 'function') root.saveExcelState();
      if (typeof root.switchOfficeMode === 'function') root.switchOfficeMode('excel');
      if (typeof root.renderExcelWorkspace === 'function') root.renderExcelWorkspace();
      toast(`Excel 표 추출 완료 (${data.sheets.length}개 시트)`);
    } catch (err) {
      toast(`Excel 추출 실패: ${err.message}`);
    }
  }

  root.NewtPdfStudio = {
    init,
    onEnterMode,
    setExternalZoom,
    loadPdfFile,
    loadPdfBytes,
    createBlankPdf,
    goToPage,
    stepPage,
    toggleThumbnails,
    setTool,
    setAnnotColor,
    undoAnnotation,
    clearPageAnnotations,
    searchText,
    openSignatureModal,
    closeSignatureModal,
    setSignColor,
    clearSignature,
    applySignature,
    getBakedPdfBytes,
    getBakedPdfBase64,
    downloadPdf,
    triggerMergePdf,
    mergePdfBytes,
    extractPagesPrompt,
    rotateCurrentPage,
    moveCurrentPage,
    deleteCurrentPage,
    exportCurrentOfficeAsPdf,
    convertWordOrLastToPdf,
    openAiModal,
    closeAiModal,
    setAiEngine,
    runPdfAi,
    sendPdfToWord,
    extractPdfTablesToExcel,
    _getTool: () => state.tool,
    _getState: () => ({
      pageCount: state.pageCount,
      currentPage: state.currentPage,
      annotCount: state.annotations.length,
      hasDoc: Boolean(state.pdfDoc),
    }),
  };
})(typeof window !== 'undefined' ? window : globalThis);
