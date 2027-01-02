/* NewtOffice Modular HTML Presentation Studio Controller (v28)
 * Full Freeform Editing: Text Boxes, Shapes, Arrows, Lines, Freeform Charts, Images,
 * Drag / 8-Handle Resize / Rotate, Template Element Styling & Repositioning,
 * User-Configurable Hover Tooltips & Draggable ⓘ Annotation Pins + Tools Ribbon API.
 */
(function (root) {
  'use strict';

  const STORAGE_KEY = 'newt_html_slides_deck_v1';
  const C = () => root.NewtHtmlSlidesCatalog;
  const R = () => root.NewtHtmlSlidesRenderer;

  const state = {
    initialized: false,
    deck: null,
    currentIdx: 0,
    externalZoomPct: 100,
    undoStack: [],
    redoStack: [],
    selectedTarget: null, // null | { kind: 'free', id } | { kind: 'bind', path }
    clipboardFree: null,
    pickerMode: 'add',
    pickerCat: '전체',
    aiEngine: 'fast',
    uploadSlotIdx: null,
    presIdx: 0,
    presTimerId: null,
    presStartTs: 0,
    presNotesOpen: false,
    presLaser: false,
    fitObserver: null,
    currentScale: 1,
    replaceFreeImageId: null,
    isPointerDragging: false,
    activeTipTarget: null,
    pointEditMode: false,
    activeVertexIdx: -1,
    shapeGalleryMode: 'add',
    shapeGalleryCat: '전체',
    drawMode: null, // null | 'polygon' | 'freehand'
    drawPoints: [],
    iconGalleryCat: '전체',
    dataEditTarget: null, // null | { kind: 'freeChart'|'freeTable'|'slideChart'|'dualLeft'|'dualRight', id? }
    dataEditRows: [],
    dataEditHlIdx: -1,
    dataEditTableHeaders: [],
    dataEditTableRows: [],
    dragSlideIdx: -1,
  };

  function currentElStyleKey() {
    if (!state.selectedTarget) return null;
    if (state.selectedTarget.kind === 'box') return state.selectedTarget.id;
    if (state.selectedTarget.kind === 'bind') return state.selectedTarget.path;
    return null;
  }

  function getActiveTheme() {
    if (C() && typeof C().resolveDeckTheme === 'function') return C().resolveDeckTheme(state.deck);
    return (C() && C().THEMES[state.deck?.theme]) || (C() && C().THEMES.navy) || { primary: '#1e3a5f', accent: '#2563eb', accentSoft: '#eff6ff', surface: '#ffffff', border: '#cbd5e1', text: '#0f172a' };
  }

  function getDesignSystem() {
    if (R() && typeof R().getDesignSystem === 'function') return R().getDesignSystem(state.deck);
    return Object.assign({ surface: 'clean', typo: 'modern', meshBg: false }, state.deck?.designSystem || {});
  }

  function getTooltipConfig() {
    if (R() && typeof R().getTooltipConfig === 'function') return R().getTooltipConfig(state.deck);
    return Object.assign({
      enabled: true, showBadge: true, style: 'dark', position: 'auto', maxWidth: 320, editorPreview: true,
    }, state.deck?.tooltipConfig || {});
  }

  function hasTipContent(tip) {
    if (!tip) return false;
    if (typeof tip === 'string') return Boolean(tip.trim());
    return Boolean(String(tip.title || '').trim() || String(tip.body || '').trim());
  }

  function normalizeTipObj(tip) {
    if (!tip) return { title: '', body: '' };
    if (typeof tip === 'string') return { title: '', body: tip.trim() };
    return { title: String(tip.title || '').trim(), body: String(tip.body || '').trim() };
  }

  function collectDeckTooltips() {
    const out = [];
    (state.deck?.slides || []).forEach((sl, sIdx) => {
      if (sl.elStyles && typeof sl.elStyles === 'object') {
        Object.entries(sl.elStyles).forEach(([path, st]) => {
          if (hasTipContent(st?.tooltip)) {
            out.push({ slideIdx: sIdx, kind: 'bind', key: path, tip: normalizeTipObj(st.tooltip) });
          }
        });
      }
      if (Array.isArray(sl.freeItems)) {
        sl.freeItems.forEach((it) => {
          if (hasTipContent(it.tooltip)) {
            out.push({ slideIdx: sIdx, kind: 'free', key: it.id, itemType: it.type, tip: normalizeTipObj(it.tooltip) });
          }
        });
      }
    });
    return out;
  }

  function hideFloatTooltip() {
    state.activeTipTarget = null;
    const f = document.getElementById('nsTooltipFloat');
    if (f) f.classList.remove('visible');
  }

  function showFloatTooltip(targetEl, fromPresenter = false) {
    const f = document.getElementById('nsTooltipFloat');
    if (!f || !targetEl) return;
    const tcfg = getTooltipConfig();
    if (!tcfg.enabled) return;
    if (!fromPresenter && (!tcfg.editorPreview || state.isPointerDragging)) return;
    if (!fromPresenter && targetEl.isContentEditable && document.activeElement === targetEl) return;
    const title = (targetEl.dataset.tipTitle || '').trim();
    const body = (targetEl.dataset.tipBody || '').trim();
    if (!title && !body) return;

    state.activeTipTarget = targetEl;
    f.textContent = '';
    if (title) {
      const td = document.createElement('div');
      td.className = 'ns-tip-title';
      td.textContent = title;
      f.appendChild(td);
    }
    if (body) {
      const bd = document.createElement('div');
      bd.className = 'ns-tip-body';
      bd.textContent = body;
      f.appendChild(bd);
    }
    const maxW = Math.max(180, Math.min(520, Number(tcfg.maxWidth) || 320));
    f.className = `ns-tooltip-float style-${tcfg.style || 'dark'}`;
    f.style.maxWidth = `${maxW}px`;
    f.style.left = '-9999px';
    f.style.top = '-9999px';
    f.classList.add('visible');

    const tr = targetEl.getBoundingClientRect();
    const fr = f.getBoundingClientRect();
    const margin = 12;
    let left = tr.left + tr.width / 2 - fr.width / 2;
    left = Math.max(margin, Math.min(window.innerWidth - fr.width - margin, left));
    let top;
    if (tcfg.position === 'top') top = tr.top - fr.height - 10;
    else if (tcfg.position === 'bottom') top = tr.bottom + 10;
    else top = (tr.top - fr.height - 12 >= margin) ? (tr.top - fr.height - 10) : (tr.bottom + 10);
    if (top < margin) top = Math.min(window.innerHeight - fr.height - margin, tr.bottom + 10);
    if (top + fr.height > window.innerHeight - margin) top = Math.max(margin, tr.top - fr.height - 10);
    f.style.left = `${Math.round(left)}px`;
    f.style.top = `${Math.round(top)}px`;
  }

  function initTooltipFloat() {
    if (!document.getElementById('nsTooltipFloat')) {
      const f = document.createElement('div');
      f.id = 'nsTooltipFloat';
      f.className = 'ns-tooltip-float';
      f.setAttribute('role', 'tooltip');
      document.body.appendChild(f);
    }
    const bindContainer = (containerId, fromPresenter) => {
      const c = document.getElementById(containerId);
      if (!c || c.dataset.tipBound === '1') return;
      c.dataset.tipBound = '1';
      c.addEventListener('mouseover', (e) => {
        const t = e.target.closest?.('[data-has-tip="1"]');
        if (t && c.contains(t)) showFloatTooltip(t, fromPresenter);
      });
      c.addEventListener('mouseout', (e) => {
        if (!state.activeTipTarget) return;
        const rel = e.relatedTarget;
        if (!rel || !state.activeTipTarget.contains(rel)) {
          const next = rel?.closest?.('[data-has-tip="1"]');
          if (next && c.contains(next)) showFloatTooltip(next, fromPresenter);
          else hideFloatTooltip();
        }
      });
      c.addEventListener('mousedown', () => hideFloatTooltip());
      c.addEventListener('scroll', () => hideFloatTooltip(), { passive: true });
    };
    bindContainer('hsStageScroll', false);
    bindContainer('hsPresStage', true);
  }

  function toast(msg) {
    if (typeof root.showToast === 'function') root.showToast(msg);
  }

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function uid(prefix = 'fi') {
    return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
  }

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state.deck));
    } catch (_) {}
    if (typeof root.markAutoSaved === 'function') root.markAutoSaved();
    window.dispatchEvent(new CustomEvent('newoffice:dirty', { detail: { mode: 'slides' } }));
  }

  function pushUndo() {
    try {
      state.undoStack.push(JSON.stringify({
        deck: state.deck,
        currentIdx: state.currentIdx,
        selectedTarget: state.selectedTarget,
      }));
      if (state.undoStack.length > 40) state.undoStack.shift();
      state.redoStack = [];
    } catch (_) {}
  }

  function undo() {
    if (!state.undoStack.length) { toast('실행 취소할 슬라이드 작업이 없습니다.'); return; }
    state.redoStack.push(JSON.stringify({
      deck: state.deck,
      currentIdx: state.currentIdx,
      selectedTarget: state.selectedTarget,
    }));
    const snap = JSON.parse(state.undoStack.pop());
    state.deck = snap.deck;
    state.currentIdx = Math.max(0, Math.min((state.deck.slides || []).length - 1, snap.currentIdx || 0));
    state.selectedTarget = snap.selectedTarget || null;
    saveState();
    renderAll();
  }

  function redo() {
    if (!state.redoStack.length) { toast('다시 실행할 슬라이드 작업이 없습니다.'); return; }
    state.undoStack.push(JSON.stringify({
      deck: state.deck,
      currentIdx: state.currentIdx,
      selectedTarget: state.selectedTarget,
    }));
    const snap = JSON.parse(state.redoStack.pop());
    state.deck = snap.deck;
    state.currentIdx = Math.max(0, Math.min((state.deck.slides || []).length - 1, snap.currentIdx || 0));
    state.selectedTarget = snap.selectedTarget || null;
    saveState();
    renderAll();
  }

  function currentSlide() {
    return (state.deck?.slides || [])[state.currentIdx] || null;
  }

  function getFreeItemById(id) {
    const sl = currentSlide();
    if (!sl || !Array.isArray(sl.freeItems)) return null;
    return sl.freeItems.find((x) => x.id === id) || null;
  }

  function getSelectedFree() {
    if (state.selectedTarget?.kind !== 'free') return null;
    return getFreeItemById(state.selectedTarget.id);
  }

  function ensureBindStyleObj(path) {
    const sl = currentSlide();
    if (!sl || !path) return null;
    if (!sl.elStyles || typeof sl.elStyles !== 'object') sl.elStyles = {};
    if (!sl.elStyles[path] || typeof sl.elStyles[path] !== 'object') sl.elStyles[path] = {};
    return sl.elStyles[path];
  }

  function loadInitialDeck() {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (parsed && Array.isArray(parsed.slides) && parsed.slides.length > 0) {
          state.deck = parsed;
          return;
        }
      }
    } catch (_) {}
    state.deck = C().getStarterTemplates()[0].build();
  }

  function setByPath(obj, path, val) {
    const parts = path.split('.');
    let cur = obj;
    for (let i = 0; i < parts.length - 1; i++) {
      const k = parts[i];
      if (cur[k] === undefined || cur[k] === null) cur[k] = {};
      cur = cur[k];
    }
    cur[parts[parts.length - 1]] = val;
  }

  function injectSlideCoreStyle() {
    const existing = document.getElementById('newtHtmlSlidesCoreCss');
    if (existing) { existing.textContent = R().SLIDE_CORE_CSS; return; }
    const st = document.createElement('style');
    st.id = 'newtHtmlSlidesCoreCss';
    st.textContent = R().SLIDE_CORE_CSS;
    document.head.appendChild(st);
  }

  function buildShellMarkup() {
    const themeOpts = Object.values(C().THEMES).map((t) => `<option value="${t.id}">${t.name}</option>`).join('');
    return `
      <div class="hs-shell">
        <div class="hs-toolbar">
          <div class="hs-tb-group">
            <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.openLayoutPicker('add')">+ 슬라이드</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.addFreeItem('text')">T 텍스트</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.addFreeItem('roundRect')">▭ 도형</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.addFreeItem('chart',{chartType:'bar'})">그래프</button>
            <button type="button" class="hs-btn ai" onclick="NewtHtmlSlides.openAiModal()">AI 생성</button>
          </div>
          <div class="hs-tb-group">
            <select id="hsThemeSelect" class="hs-select" title="전체 테마" onchange="NewtHtmlSlides.setTheme(this.value)">${themeOpts}</select>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.exportHtml()">.html 저장</button>
            <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.startPresentation(false)">발표</button>
          </div>
        </div>

        <div class="hs-body">
          <aside class="hs-rail">
            <div class="hs-rail-list" id="hsRailList"></div>
            <div class="hs-rail-footer">
              <button type="button" class="hs-btn primary" style="width:100%;justify-content:center;" onclick="NewtHtmlSlides.openLayoutPicker('add')">+ 새 슬라이드</button>
            </div>
          </aside>

          <div class="hs-center">
            <div class="hs-stage-scroll" id="hsStageScroll">
              <div class="hs-stage-sizer" id="hsStageSizer"></div>
            </div>
            <div class="hs-notes-bar">
              <label for="hsNotesInput">발표자 노트</label>
              <input id="hsNotesInput" type="text" placeholder="이 슬라이드에서 강조할 발표 메모를 입력하세요..." oninput="NewtHtmlSlides.setNotes(this.value)"/>
            </div>
          </div>

          <aside class="hs-inspector" id="hsInspector"></aside>
        </div>
      </div>
      <input type="file" id="hsImgUploadInput" hidden accept="image/*"/>
      <input type="file" id="hsFreeImgInput" hidden accept="image/*"/>
    `;
  }

  function ensureModals() {
    if (document.getElementById('hsPickerModal')) return;

    const picker = document.createElement('div');
    picker.id = 'hsPickerModal';
    picker.className = 'hs-modal-backdrop';
    picker.innerHTML = `
      <div class="hs-modal-card" role="dialog" aria-modal="true" aria-label="슬라이드 유형 선택">
        <div class="hs-modal-head">
          <h3 id="hsPickerTitle">슬라이드 유형 선택 (16종)</h3>
          <button type="button" class="hs-modal-close" onclick="NewtHtmlSlides.closeModals()">×</button>
        </div>
        <div class="hs-modal-body">
          <div class="hs-cat-bar" id="hsPickerCats"></div>
          <div class="hs-picker-grid" id="hsPickerGrid"></div>
        </div>
      </div>`;
    picker.addEventListener('click', (e) => { if (e.target === picker) closeModals(); });
    document.body.appendChild(picker);

    const tplModal = document.createElement('div');
    tplModal.id = 'hsTemplateModal';
    tplModal.className = 'hs-modal-backdrop';
    tplModal.innerHTML = `
      <div class="hs-modal-card" role="dialog" aria-modal="true" aria-label="프레젠테이션 템플릿">
        <div class="hs-modal-head">
          <h3>실무 HTML 프레젠테이션 템플릿</h3>
          <button type="button" class="hs-modal-close" onclick="NewtHtmlSlides.closeModals()">×</button>
        </div>
        <div class="hs-modal-body">
          <div class="hs-tpl-grid" id="hsTplGrid"></div>
        </div>
      </div>`;
    tplModal.addEventListener('click', (e) => { if (e.target === tplModal) closeModals(); });
    document.body.appendChild(tplModal);

    const aiModal = document.createElement('div');
    aiModal.id = 'hsAiModal';
    aiModal.className = 'hs-modal-backdrop';
    const themeOpts = Object.values(C().THEMES).map((t) => `<option value="${t.id}">${t.name}</option>`).join('');
    aiModal.innerHTML = `
      <div class="hs-modal-card narrow" role="dialog" aria-modal="true" aria-label="AI 슬라이드 덱 자동 생성">
        <div class="hs-modal-head">
          <h3>AI HTML 슬라이드 자동 생성</h3>
          <button type="button" class="hs-modal-close" onclick="NewtHtmlSlides.closeModals()">×</button>
        </div>
        <div class="hs-modal-body">
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.loadSourceFromWord()">현재 Word 내용 불러오기</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.loadSourceFromExcel()">현재 Excel 표 불러오기</button>
          </div>
          <div>
            <label style="display:block;font-size:12px;font-weight:700;color:#334155;margin-bottom:4px;">주제 · 회의 메모 · 원본 텍스트</label>
            <textarea id="hsAiPrompt" class="hs-insp-textarea" style="min-height:130px;" placeholder="예: 2027년 상반기 설비 자동화 투자 검토 보고서. 비용 절감 28%, 리드타임 단축, 단계별 로드맵 포함."></textarea>
          </div>
          <div class="hs-insp-grid2">
            <div>
              <label class="hs-insp-lbl">슬라이드 장수</label>
              <select id="hsAiCount" class="hs-insp-select">
                <option value="5">5장 (간결 요약)</option>
                <option value="7" selected>7장 (표준 보고)</option>
                <option value="9">9장 (상세 분석)</option>
                <option value="12">12장 (종합 발표)</option>
              </select>
            </div>
            <div>
              <label class="hs-insp-lbl">테마</label>
              <select id="hsAiTheme" class="hs-insp-select">${themeOpts}</select>
            </div>
          </div>
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;">
            <div class="hs-seg" style="width:140px;">
              <button type="button" id="hsAiEngFast" class="active" onclick="NewtHtmlSlides.setAiEngine('fast')">Flash</button>
              <button type="button" id="hsAiEngAgy" onclick="NewtHtmlSlides.setAiEngine('agy')">AGY</button>
            </div>
            <button type="button" class="hs-btn primary" id="hsAiSubmitBtn" style="height:36px;padding:0 18px;" onclick="NewtHtmlSlides.runAiGenerate()">슬라이드 자동 생성</button>
          </div>
          <div id="hsAiStatus" style="font-size:12px;color:#475569;"></div>
        </div>
      </div>`;
    aiModal.addEventListener('click', (e) => { if (e.target === aiModal) closeModals(); });
    document.body.appendChild(aiModal);

    const pres = document.createElement('div');
    pres.id = 'hsPresenter';
    pres.className = 'hs-presenter';
    pres.innerHTML = `
      <div class="hs-pres-progress" id="hsPresProgress"></div>
      <div class="hs-laser-dot" id="hsLaserDot"></div>
      <div class="hs-pres-stage" id="hsPresStage"></div>
      <div class="hs-pres-notes" id="hsPresNotes"></div>
      <div class="hs-pres-overview" id="hsPresOverview"><div class="hs-pres-ov-grid" id="hsPresOvGrid"></div></div>
      <div class="hs-pres-hud">
        <button type="button" onclick="NewtHtmlSlides.stepPres(-1)">◀</button>
        <span id="hsPresCounter">1 / 1</span>
        <span id="hsPresTimer" style="color:#cbd5e1;font-variant-numeric:tabular-nums;">00:00</span>
        <button type="button" onclick="NewtHtmlSlides.stepPres(1)">▶</button>
        <button type="button" onclick="NewtHtmlSlides.togglePresOverview()">목록(G)</button>
        <button type="button" onclick="NewtHtmlSlides.togglePresNotes()">노트(N)</button>
        <button type="button" id="hsPresTipBtn" onclick="NewtHtmlSlides.toggleTooltipsEnabled()">주석 ON(T)</button>
        <button type="button" onclick="NewtHtmlSlides.togglePresLaser()">레이저(L)</button>
        <button type="button" class="exit" onclick="NewtHtmlSlides.closePresentation()">종료</button>
      </div>`;
    pres.addEventListener('mousemove', (e) => {
      if (!state.presLaser) return;
      const dot = document.getElementById('hsLaserDot');
      if (dot) { dot.style.left = `${e.clientX}px`; dot.style.top = `${e.clientY}px`; }
    });
    let tx = 0;
    pres.addEventListener('touchstart', (e) => { tx = e.touches[0].clientX; }, { passive: true });
    pres.addEventListener('touchend', (e) => {
      const dx = e.changedTouches[0].clientX - tx;
      if (Math.abs(dx) > 50) stepPres(dx < 0 ? 1 : -1);
    }, { passive: true });
    document.body.appendChild(pres);

    const tipModal = document.createElement('div');
    tipModal.id = 'hsTooltipModal';
    tipModal.className = 'hs-modal-backdrop';
    tipModal.innerHTML = `
      <div class="hs-modal-card narrow" role="dialog" aria-modal="true" aria-label="호버 주석 및 툴팁 설정">
        <div class="hs-modal-head">
          <h3>호버 주석(툴팁) 편집 및 표시 설정</h3>
          <button type="button" class="hs-modal-close" onclick="NewtHtmlSlides.closeModals()">×</button>
        </div>
        <div class="hs-modal-body">
          <div id="hsTipTargetCard" class="hs-tip-cfg-card">
            <div style="font-size:12px;font-weight:800;color:#4f46e5;" id="hsTipTargetLabel">선택한 요소 주석</div>
            <div id="hsTipEditorFields" style="display:flex;flex-direction:column;gap:8px;">
              <div>
                <label class="hs-insp-lbl">주석 제목 (선택)</label>
                <input id="hsTipTitleInput" class="hs-insp-input" placeholder="예: 데이터 산출 기준"/>
              </div>
              <div>
                <label class="hs-insp-lbl">주석 본문 (마우스 호버 시 표시, 여러 줄 가능)</label>
                <textarea id="hsTipBodyInput" class="hs-insp-textarea" style="min-height:90px;" placeholder="예: 2026년 4분기 실측 기준\n설비 가동률 94.2% 반영"></textarea>
              </div>
            </div>
            <div id="hsTipNoTargetHint" style="display:none;font-size:12px;color:#475569;line-height:1.5;">
              슬라이드 위의 텍스트·도형·그래프를 클릭한 뒤 다시 열거나, 아래 버튼으로 <b>주석 핀(ⓘ)</b>을 삽입하면 어느 위치에나 호버 주석을 배치할 수 있습니다.
              <div style="margin-top:8px;">
                <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.closeModals(); NewtHtmlSlides.addFreeItem('pin');">+ 현재 슬라이드에 주석 핀(ⓘ) 추가</button>
              </div>
            </div>
          </div>

          <div class="hs-tip-cfg-card">
            <div style="font-size:12px;font-weight:800;color:#0f172a;">호버 툴팁 전체 사용자 설정</div>
            <label class="hs-tip-check-row"><input type="checkbox" id="hsTipCfgEnabled"/> 마우스 호버 시 주석 툴팁 사용 (발표 · .html 내보내기 공통)</label>
            <label class="hs-tip-check-row"><input type="checkbox" id="hsTipCfgEditor"/> 편집 화면에서도 마우스 호버 미리보기</label>
            <label class="hs-tip-check-row"><input type="checkbox" id="hsTipCfgBadge"/> 주석 표시 배지(점선 · ⓘ 원형 아이콘) 보이기</label>
            <div class="hs-insp-grid2">
              <div>
                <label class="hs-insp-lbl">툴팁 디자인 스타일</label>
                <select id="hsTipCfgStyle" class="hs-insp-select">
                  <option value="dark">다크 글래스</option>
                  <option value="light">클린 라이트</option>
                  <option value="accent">강조 블루</option>
                </select>
              </div>
              <div>
                <label class="hs-insp-lbl">기본 표시 위치</label>
                <select id="hsTipCfgPos" class="hs-insp-select">
                  <option value="auto">자동 (화면 경계 회피)</option>
                  <option value="top">요소 위쪽</option>
                  <option value="bottom">요소 아래쪽</option>
                </select>
              </div>
            </div>
            <div>
              <label class="hs-insp-lbl">최대 너비 (px): <span id="hsTipCfgMaxWVal">320</span>px</label>
              <input type="range" id="hsTipCfgMaxW" min="200" max="480" step="20" value="320" style="width:100%;" oninput="document.getElementById('hsTipCfgMaxWVal').textContent=this.value"/>
            </div>
          </div>

          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;">
            <button type="button" class="hs-btn" id="hsTipClearBtn" style="color:#b91c1c;" onclick="NewtHtmlSlides.clearSelectedTooltip(); NewtHtmlSlides.closeModals();">선택 주석 삭제</button>
            <div style="display:flex;gap:8px;margin-left:auto;">
              <button type="button" class="hs-btn" onclick="NewtHtmlSlides.closeModals()">취소</button>
              <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.saveTooltipModal()">저장 및 적용</button>
            </div>
          </div>
        </div>
      </div>`;
    tipModal.addEventListener('click', (e) => { if (e.target === tipModal) closeModals(); });
    document.body.appendChild(tipModal);

    const tipListModal = document.createElement('div');
    tipListModal.id = 'hsTooltipListModal';
    tipListModal.className = 'hs-modal-backdrop';
    tipListModal.innerHTML = `
      <div class="hs-modal-card narrow" role="dialog" aria-modal="true" aria-label="전체 호버 주석 목록">
        <div class="hs-modal-head">
          <h3 id="hsTipListTitle">호버 주석(툴팁) 전체 목록</h3>
          <button type="button" class="hs-modal-close" onclick="NewtHtmlSlides.closeModals()">×</button>
        </div>
        <div class="hs-modal-body">
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.closeModals(); NewtHtmlSlides.addFreeItem('pin');">+ 현재 슬라이드에 주석 핀 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.closeModals(); NewtHtmlSlides.openTooltipSettings();">⚙ 툴팁 표시 설정</button>
          </div>
          <div id="hsTipListBody" class="hs-tip-list"></div>
        </div>
      </div>`;
    tipListModal.addEventListener('click', (e) => { if (e.target === tipListModal) closeModals(); });
    document.getElementById('hsTooltipListModal')?.remove();
    document.body.appendChild(tipListModal);
    tipListModal.querySelector('#hsTipListBody')?.addEventListener('click', (e) => {
      const btn = e.target.closest?.('button[data-tip-act]');
      if (!btn) return;
      const act = btn.dataset.tipAct;
      const sIdx = Number(btn.dataset.sidx);
      const kind = btn.dataset.kind;
      const key = btn.dataset.key;
      if (act === 'jump') jumpToTooltip(sIdx, kind, key);
      else if (act === 'del') deleteTooltipAt(sIdx, kind, key);
    });

    const shapeModal = document.createElement('div');
    shapeModal.id = 'hsShapeModal';
    shapeModal.className = 'hs-modal-backdrop';
    shapeModal.innerHTML = `
      <div class="hs-modal-card" role="dialog" aria-modal="true" aria-label="프리젠테이션 벡터 도형 갤러리">
        <div class="hs-modal-head">
          <h3 id="hsShapeModalTitle">벡터 도형 선택 (36종)</h3>
          <button type="button" class="hs-modal-close" onclick="NewtHtmlSlides.closeModals()">×</button>
        </div>
        <div class="hs-modal-body">
          <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;justify-content:space-between;">
            <div class="hs-cat-bar" id="hsShapeCats" style="margin:0;"></div>
            <div style="display:flex;gap:6px;flex-shrink:0;">
              <button type="button" class="hs-btn" onclick="NewtHtmlSlides.closeModals(); NewtHtmlSlides.startDrawShapeMode('polygon');">✏️ 자유 다각형 그리기</button>
              <button type="button" class="hs-btn" onclick="NewtHtmlSlides.closeModals(); NewtHtmlSlides.startDrawShapeMode('freehand');">〰️ 자유 곡선 그리기</button>
            </div>
          </div>
          <div class="hs-shape-grid" id="hsShapeGrid"></div>
          <div style="font-size:11.5px;color:#64748b;">도형을 삽입한 뒤 <b>✦ 점 편집</b>을 누르면 꼭짓점을 드래그·추가·삭제·곡선화하여 원하는 어떤 모양으로든 자유롭게 변형할 수 있습니다.</div>
        </div>
      </div>`;
    shapeModal.addEventListener('click', (e) => { if (e.target === shapeModal) closeModals(); });
    document.body.appendChild(shapeModal);

    // Palette Studio Modal (12 Designer Moods + 1-Color Harmonic Generator + Surface/Typo)
    const palModal = document.createElement('div');
    palModal.id = 'hsPaletteModal';
    palModal.className = 'hs-modal-backdrop';
    palModal.innerHTML = `
      <div class="hs-modal-card" role="dialog" aria-modal="true" aria-label="팔레트 및 디자인 스튜디오">
        <div class="hs-modal-head">
          <h3>팔레트 스튜디오 · 색감 자동 통일</h3>
          <button type="button" class="hs-modal-close" onclick="NewtHtmlSlides.closeModals()">×</button>
        </div>
        <div class="hs-modal-body" style="gap:14px;">
          <div class="hs-pal-gen-card">
            <div style="font-size:12.5px;font-weight:800;color:#0f172a;">기준 색 1개로 조화로운 팔레트 자동 생성</div>
            <div style="display:flex;flex-wrap:wrap;align-items:center;gap:10px;">
              <label style="display:flex;align-items:center;gap:6px;font-size:12px;font-weight:700;color:#334155;">
                기준 색
                <input type="color" id="hsPalBaseHex" value="#1e3a5f" class="hs-insp-color" style="width:48px;height:32px;" oninput="NewtHtmlSlides.previewCustomPalette()"/>
              </label>
              <select id="hsPalMode" class="hs-insp-select" style="width:110px;" onchange="NewtHtmlSlides.previewCustomPalette()">
                <option value="light">라이트 모드</option>
                <option value="dark">다크 모드</option>
              </select>
              <select id="hsPalHarmony" class="hs-insp-select" style="width:130px;" onchange="NewtHtmlSlides.previewCustomPalette()">
                <option value="analogous">조화: 유사색(세련)</option>
                <option value="mono">조화: 모노톤(차분)</option>
                <option value="complement">조화: 보색(강조)</option>
                <option value="triadic">조화: 트라이어드</option>
              </select>
              <div id="hsPalPreviewBar" class="hs-pal-swatch-bar"></div>
            </div>
            <div style="display:flex;gap:8px;flex-wrap:wrap;">
              <button type="button" class="hs-btn" onclick="NewtHtmlSlides.applyCustomPalette(null,null,null,false)">이 팔레트 적용</button>
              <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.applyCustomPalette(null,null,null,true)">팔레트 적용 + 전체 색감 통일</button>
              <button type="button" class="hs-btn" onclick="NewtHtmlSlides.unifyDeckColors(); NewtHtmlSlides.closeModals();">현재 테마로 전체 통일</button>
            </div>
          </div>

          <div>
            <div style="font-size:12px;font-weight:800;color:#334155;margin-bottom:8px;">디자이너 무드 프리셋 (12종)</div>
            <div id="hsPalPresetGrid" class="hs-pal-grid"></div>
          </div>

          <div class="hs-pal-gen-card">
            <div style="display:grid;grid-template-columns:1fr 1fr auto auto;gap:10px;align-items:end;">
              <div>
                <label class="hs-insp-lbl">카드 · 도형 디자인 질감</label>
                <select id="hsPalSurface" class="hs-insp-select" onchange="NewtHtmlSlides.setDesignSystem({surface:this.value})">
                  <option value="clean">클린 미니멀 (헤어라인)</option>
                  <option value="elevated">소프트 섀도우 (입체)</option>
                  <option value="glass">글래스 모피즘 (반투명)</option>
                  <option value="executive">볼드 임원보고 (상단 바)</option>
                </select>
              </div>
              <div>
                <label class="hs-insp-lbl">타이포그래피 조합</label>
                <select id="hsPalTypo" class="hs-insp-select" onchange="NewtHtmlSlides.setDesignSystem({typo:this.value})">
                  <option value="modern">모던 산세리프 (Pretendard)</option>
                  <option value="editorial">에디토리얼 (명조+고딕)</option>
                  <option value="classic">IR 클래식 (정통 세리프)</option>
                  <option value="bold">테크 볼드 (강한 임팩트)</option>
                </select>
              </div>
              <button type="button" class="hs-btn" id="hsPalMeshBtn" onclick="NewtHtmlSlides.toggleMeshBg()">메쉬 배경</button>
              <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.autoPolishSlide(); NewtHtmlSlides.closeModals();">✨ 자동 다듬기</button>
            </div>
          </div>
        </div>
      </div>`;
    palModal.addEventListener('click', (e) => { if (e.target === palModal) closeModals(); });
    document.body.appendChild(palModal);

    // Mini-Excel Data & Table Editor Modal (Charts + Freeform Tables + Excel TSV Paste)
    const dataModal = document.createElement('div');
    dataModal.id = 'hsDataEditorModal';
    dataModal.className = 'hs-modal-backdrop';
    dataModal.innerHTML = `
      <div class="hs-modal-card narrow" role="dialog" aria-modal="true" aria-label="데이터 및 표 편집기" style="max-width:680px;">
        <div class="hs-modal-head">
          <h3 id="hsDataModalTitle">그래프 · 표 데이터 편집</h3>
          <button type="button" class="hs-modal-close" onclick="NewtHtmlSlides.closeModals()">×</button>
        </div>
        <div class="hs-modal-body" style="gap:10px;">
          <div id="hsDataChartControls" style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;">
            <select id="hsDataChartType" class="hs-insp-select" style="width:110px;">
              <option value="bar">세로 막대</option>
              <option value="hbar">가로 막대</option>
              <option value="line">꺾은선</option>
              <option value="donut">도넛</option>
            </select>
            <input id="hsDataChartTitle" class="hs-insp-input" style="flex:1;min-width:160px;" placeholder="그래프 제목"/>
            <input id="hsDataChartUnit" class="hs-insp-input" style="width:78px;" placeholder="단위"/>
          </div>
          <div id="hsDataTableControls" style="display:none;flex-wrap:wrap;gap:6px;align-items:center;">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides._deModTable('addRow')">+ 행</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides._deModTable('delRow')">- 행</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides._deModTable('addCol')">+ 열</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides._deModTable('delCol')">- 열</button>
            <select id="hsDataHlCol" class="hs-insp-select" style="width:130px;margin-left:auto;"></select>
          </div>
          <div id="hsDataGridWrap" class="hs-de-grid-wrap"></div>
          <div id="hsDataChartRowBtns" style="display:flex;gap:8px;align-items:center;">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.addDataEditorRow()">+ 행 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides._setDataHl(-1)">강조 해제 (전체 컬러)</button>
            <span style="font-size:11px;color:#64748b;margin-left:auto;">★ 선택 시 핵심 막대 1개만 강조(컨설팅 모드)</span>
          </div>
          <div class="hs-pal-gen-card" style="padding:10px 12px;">
            <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">
              <span style="font-size:11.5px;font-weight:800;color:#334155;">엑셀 복사·붙여넣기 (탭/쉼표 구분)</span>
              <button type="button" class="hs-btn" style="height:26px;font-size:11px;" onclick="NewtHtmlSlides.parseDataEditorPaste()">붙여넣기 적용</button>
            </div>
            <textarea id="hsDataPasteBox" class="hs-insp-textarea" style="min-height:60px;font-family:Consolas,monospace;font-size:12px;" placeholder="예: 1분기&#9;120&#10;2분기&#9;185&#10;3분기&#9;210"></textarea>
          </div>
          <div style="display:flex;justify-content:flex-end;gap:8px;">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.closeModals()">취소</button>
            <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.applyDataEditor()">적용하기</button>
          </div>
        </div>
      </div>`;
    dataModal.addEventListener('click', (e) => { if (e.target === dataModal) closeModals(); });
    document.body.appendChild(dataModal);

    // 48 Minimal Vector Icons Modal
    const iconModal = document.createElement('div');
    iconModal.id = 'hsIconModal';
    iconModal.className = 'hs-modal-backdrop';
    iconModal.innerHTML = `
      <div class="hs-modal-card" role="dialog" aria-modal="true" aria-label="미니멀 벡터 아이콘 선택">
        <div class="hs-modal-head">
          <h3>미니멀 벡터 아이콘 (48종)</h3>
          <button type="button" class="hs-modal-close" onclick="NewtHtmlSlides.closeModals()">×</button>
        </div>
        <div class="hs-modal-body">
          <div class="hs-cat-bar" id="hsIconCats"></div>
          <div class="hs-icon-grid" id="hsIconGrid"></div>
        </div>
      </div>`;
    iconModal.addEventListener('click', (e) => { if (e.target === iconModal) closeModals(); });
    document.body.appendChild(iconModal);
  }

  function closeModals() {
    hideFloatTooltip();
    document.querySelectorAll('.hs-modal-backdrop.open').forEach((m) => m.classList.remove('open'));
  }

  function init() {
    if (state.initialized) return;
    const host = document.getElementById('view-slides');
    if (!host) return;
    injectSlideCoreStyle();
    loadInitialDeck();
    host.innerHTML = buildShellMarkup();
    ensureModals();

    // Template image_split / hero_image / photo_grid slot upload
    document.getElementById('hsImgUploadInput')?.addEventListener('change', (e) => {
      const file = e.target.files?.[0];
      e.target.value = '';
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        const sl = currentSlide();
        if (!sl) return;
        pushUndo();
        if (state.uploadSlotIdx !== null && Array.isArray(sl.photos) && sl.photos[state.uploadSlotIdx]) {
          sl.photos[state.uploadSlotIdx].imageUrl = reader.result;
          state.uploadSlotIdx = null;
        } else {
          sl.imageUrl = reader.result;
        }
        saveState();
        renderAll();
      };
      reader.readAsDataURL(file);
    });

    // Freeform image add/replace upload
    document.getElementById('hsFreeImgInput')?.addEventListener('change', (e) => {
      const file = e.target.files?.[0];
      e.target.value = '';
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        const sl = currentSlide();
        if (!sl) return;
        pushUndo();
        if (state.replaceFreeImageId) {
          const it = getFreeItemById(state.replaceFreeImageId);
          state.replaceFreeImageId = null;
          if (it) { it.imageUrl = reader.result; saveState(); renderAll(); return; }
        }
        if (!Array.isArray(sl.freeItems)) sl.freeItems = [];
        const newItem = {
          id: uid('img'), type: 'image', x: 390, y: 170, w: 460, h: 320,
          imageUrl: reader.result, fit: 'contain', opacity: 1, rotate: 0,
        };
        sl.freeItems.push(newItem);
        state.selectedTarget = { kind: 'free', id: newItem.id };
        saveState();
        renderAll();
        toast('이미지가 슬라이드에 추가되었습니다.');
      };
      reader.readAsDataURL(file);
    });

    const stageScroll = document.getElementById('hsStageScroll');
    if (stageScroll && typeof ResizeObserver !== 'undefined') {
      state.fitObserver = new ResizeObserver(() => fitStageAndThumbs());
      state.fitObserver.observe(stageScroll);
    }

    window.addEventListener('keydown', (e) => {
      const pres = document.getElementById('hsPresenter');
      if (pres && pres.classList.contains('open')) {
        if (e.key === 'ArrowRight' || e.key === ' ') { e.preventDefault(); stepPres(1); }
        else if (e.key === 'ArrowLeft') stepPres(-1);
        else if (e.key.toLowerCase() === 'g') togglePresOverview();
        else if (e.key.toLowerCase() === 'n') togglePresNotes();
        else if (e.key.toLowerCase() === 't') toggleTooltipsEnabled();
        else if (e.key.toLowerCase() === 'l') togglePresLaser();
        else if (e.key === 'Escape') {
          const ov = document.getElementById('hsPresOverview');
          if (ov && ov.classList.contains('open')) ov.classList.remove('open');
          else closePresentation();
        }
        return;
      }
      if (typeof currentMode === 'undefined' || currentMode !== 'slides') return;
      if (state.drawMode) {
        if (e.key === 'Escape') { e.preventDefault(); cancelDrawShapeMode(); }
        else if (e.key === 'Enter' && state.drawMode === 'polygon') { e.preventDefault(); finishDrawShapeMode(); }
        return;
      }
      const active = document.activeElement;
      const editing = active && (active.tagName === 'INPUT' || active.tagName === 'TEXTAREA' || active.tagName === 'SELECT' || active.isContentEditable);
      if (e.key === 'F5') { e.preventDefault(); startPresentation(false); return; }
      if (editing) return;
      if (state.pointEditMode) {
        if (e.key === 'Escape') { e.preventDefault(); exitPointEditMode(); return; }
        if ((e.key === 'Delete' || e.key === 'Backspace') && state.activeVertexIdx >= 0) {
          e.preventDefault();
          deleteSelectedVertex();
          return;
        }
      }
      const k = e.key.toLowerCase();
      if ((e.ctrlKey || e.metaKey) && k === 'z' && !e.shiftKey) { e.preventDefault(); undo(); }
      else if ((e.ctrlKey || e.metaKey) && (k === 'y' || (k === 'z' && e.shiftKey))) { e.preventDefault(); redo(); }
      else if ((e.ctrlKey || e.metaKey) && k === 'c' && state.selectedTarget?.kind === 'free') { e.preventDefault(); copySelectedFree(); }
      else if ((e.ctrlKey || e.metaKey) && k === 'x' && state.selectedTarget?.kind === 'free') { e.preventDefault(); cutSelectedFree(); }
      else if ((e.ctrlKey || e.metaKey) && k === 'v' && state.clipboardFree) { e.preventDefault(); pasteFreeItem(); }
      else if ((e.ctrlKey || e.metaKey) && k === 'd' && state.selectedTarget?.kind === 'free') { e.preventDefault(); duplicateSelectedFree(); }
      else if ((e.key === 'Delete' || e.key === 'Backspace') && state.selectedTarget?.kind === 'free') { e.preventDefault(); deleteSelectedFree(); }
      else if ((e.key === 'Delete' || e.key === 'Backspace') && state.selectedTarget?.kind === 'box') { e.preventDefault(); hideSelectedBox(); }
      else if (state.selectedTarget && ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(e.key)) {
        e.preventDefault();
        const step = e.shiftKey ? 16 : 4;
        nudgeSelectedTarget(
          e.key === 'ArrowLeft' ? -step : (e.key === 'ArrowRight' ? step : 0),
          e.key === 'ArrowUp' ? -step : (e.key === 'ArrowDown' ? step : 0)
        );
      }
    });

    state.initialized = true;
    initTooltipFloat();
    renderAll();
  }

  function onEnterMode() {
    if (!state.initialized) init();
    renderAll();
    requestAnimationFrame(() => fitStageAndThumbs());
  }

  function setExternalZoom(pct) {
    state.externalZoomPct = Math.max(40, Math.min(200, Number(pct) || 100));
    fitStageAndThumbs();
  }

  function fitStageAndThumbs() {
    const scrollEl = document.getElementById('hsStageScroll');
    const sizer = document.getElementById('hsStageSizer');
    if (scrollEl && sizer) {
      const availW = Math.max(260, scrollEl.clientWidth - (window.innerWidth <= 900 ? 20 : 44));
      const availH = Math.max(160, scrollEl.clientHeight - (window.innerWidth <= 900 ? 20 : 44));
      const fit = Math.min(availW / 1280, availH / 720);
      const scale = Math.max(0.2, fit * (state.externalZoomPct / 100));
      state.currentScale = scale;
      sizer.style.width = `${Math.round(1280 * scale)}px`;
      sizer.style.height = `${Math.round(720 * scale)}px`;
      const sl = sizer.querySelector('.ns-slide');
      if (sl) sl.style.transform = `scale(${scale})`;
    }
    document.querySelectorAll('#hsRailList .hs-thumb-card').forEach((card) => {
      const sl = card.querySelector('.ns-slide');
      if (sl && card.clientWidth > 0) sl.style.transform = `scale(${card.clientWidth / 1280})`;
    });
  }

  function syncRibbonValues() {
    const fSel = document.getElementById('hsRibbonFont');
    const sSel = document.getElementById('hsRibbonFontSize');
    const sl = currentSlide();
    let style = null;
    if (state.selectedTarget?.kind === 'free') style = getSelectedFree();
    else if (state.selectedTarget?.kind === 'bind') style = sl?.elStyles?.[state.selectedTarget.path] || null;
    if (fSel) {
      fSel.querySelectorAll('option[data-custom="1"]').forEach((o) => o.remove());
      const fv = style?.fontFamily || "'Pretendard','Malgun Gothic',sans-serif";
      if (!Array.from(fSel.options).some((o) => o.value === fv)) {
        const opt = document.createElement('option');
        opt.value = fv;
        opt.textContent = fv.split(',')[0].replace(/['"]/g, '').trim() || fv;
        opt.dataset.custom = '1';
        fSel.appendChild(opt);
      }
      fSel.value = fv;
    }
    if (sSel) {
      sSel.querySelectorAll('option[data-custom="1"]').forEach((o) => o.remove());
      const sv = style?.fontSize ? String(Math.round(style.fontSize)) : '20';
      if (!Array.from(sSel.options).some((o) => o.value === sv)) {
        const opt = document.createElement('option');
        opt.value = sv;
        opt.textContent = sv;
        opt.dataset.custom = '1';
        sSel.appendChild(opt);
      }
      sSel.value = sv;
    }
    const tcfg = getTooltipConfig();
    const tBtn = document.getElementById('hsRibbonTooltipToggle');
    if (tBtn) {
      tBtn.classList.toggle('active', Boolean(tcfg.enabled));
      tBtn.textContent = tcfg.enabled ? '호버 툴팁 ON' : '호버 툴팁 OFF';
    }
    const bBtn = document.getElementById('hsRibbonTooltipBadgeToggle');
    if (bBtn) {
      bBtn.classList.toggle('active', Boolean(tcfg.showBadge));
      bBtn.textContent = tcfg.showBadge ? '표시 배지 ON' : '표시 배지 OFF';
    }
    const tStyle = document.getElementById('hsRibbonTooltipStyle');
    if (tStyle) tStyle.value = tcfg.style || 'dark';
    const tPos = document.getElementById('hsRibbonTooltipPos');
    if (tPos) tPos.value = tcfg.position || 'auto';
    const ds = getDesignSystem();
    const sfSel = document.getElementById('hsRibbonSurface');
    if (sfSel) sfSel.value = ds.surface || 'clean';
    const tySel = document.getElementById('hsRibbonTypo');
    if (tySel) tySel.value = ds.typo || 'modern';
    const msBtn = document.getElementById('hsRibbonMeshToggle');
    if (msBtn) {
      msBtn.classList.toggle('active', Boolean(ds.meshBg));
      msBtn.textContent = ds.meshBg ? '메쉬 배경 ON' : '메쉬 배경 OFF';
    }
  }

  function renderStatusBar() {
    if (typeof currentMode === 'undefined' || currentMode !== 'slides') return;
    const ready = document.getElementById('statusReadyText');
    const ctx = document.getElementById('statusContextInfo');
    const met = document.getElementById('statusMetricsText');
    const total = state.deck?.slides?.length || 0;
    const sl = currentSlide();
    const def = sl ? C().getTypeDef(sl.type) : null;
    const freeCnt = (sl?.freeItems || []).length;
    if (ready) ready.textContent = `슬라이드 ${state.currentIdx + 1} / ${total}`;
    if (ctx) ctx.textContent = `HTML 슬라이드 · ${getActiveTheme().name || '네이비'}`;
    if (met) met.textContent = `${def ? def.name : '16:9'}${freeCnt ? ` · 자유 개체 ${freeCnt}개` : ''}`;
  }

  function reorderSlide(fromIdx, toIdx) {
    const slides = state.deck?.slides;
    if (!Array.isArray(slides)) return;
    if (fromIdx < 0 || fromIdx >= slides.length || toIdx < 0 || toIdx >= slides.length || fromIdx === toIdx) return;
    pushUndo();
    const curId = slides[state.currentIdx]?.id;
    const [moved] = slides.splice(fromIdx, 1);
    slides.splice(toIdx, 0, moved);
    const newCur = slides.findIndex((s) => s.id === curId);
    state.currentIdx = newCur >= 0 ? newCur : Math.max(0, Math.min(slides.length - 1, toIdx));
    state.selectedTarget = null;
    state.pointEditMode = false;
    state.activeVertexIdx = -1;
    saveState();
    renderAll();
    toast(`슬라이드 ${fromIdx + 1}번 → ${toIdx + 1}번으로 이동했습니다.`);
  }

  function renderRail() {
    const list = document.getElementById('hsRailList');
    if (!list || !state.deck) return;
    list.innerHTML = '';
    const total = state.deck.slides.length;
    const clearDropMarks = () => list.querySelectorAll('.drop-before,.drop-after,.dragging').forEach((x) => x.classList.remove('drop-before', 'drop-after', 'dragging'));
    state.deck.slides.forEach((s, i) => {
      const row = document.createElement('div');
      row.className = `hs-thumb-row${i === state.currentIdx ? ' active' : ''}`;
      row.draggable = true;
      row.dataset.slideIdx = String(i);
      row.title = '클릭: 슬라이드 선택 · 드래그: 순서 변경';
      row.innerHTML = `<span class="hs-thumb-num">${i + 1}</span><div class="hs-thumb-card">${R().renderSlideHtml(s, state.deck, i, total, false, null)}</div>`;
      row.onclick = () => {
        state.currentIdx = i;
        state.selectedTarget = null;
        state.pointEditMode = false;
        state.activeVertexIdx = -1;
        state.drawMode = null;
        state.drawPoints = [];
        renderAll();
      };
      row.addEventListener('dragstart', (e) => {
        state.dragSlideIdx = i;
        row.classList.add('dragging');
        if (e.dataTransfer) {
          e.dataTransfer.effectAllowed = 'move';
          e.dataTransfer.setData('text/plain', String(i));
        }
      });
      row.addEventListener('dragover', (e) => {
        e.preventDefault();
        if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
        const r = row.getBoundingClientRect();
        const isHoriz = window.innerWidth <= 900;
        const isBefore = isHoriz ? (e.clientX < r.left + r.width / 2) : (e.clientY < r.top + r.height / 2);
        list.querySelectorAll('.drop-before,.drop-after').forEach((x) => x.classList.remove('drop-before', 'drop-after'));
        row.classList.add(isBefore ? 'drop-before' : 'drop-after');
      });
      row.addEventListener('dragleave', () => {
        row.classList.remove('drop-before', 'drop-after');
      });
      row.addEventListener('drop', (e) => {
        e.preventDefault();
        e.stopPropagation();
        const fromIdx = state.dragSlideIdx >= 0 ? state.dragSlideIdx : Number(e.dataTransfer?.getData('text/plain'));
        const isBefore = row.classList.contains('drop-before');
        clearDropMarks();
        state.dragSlideIdx = -1;
        if (!Number.isFinite(fromIdx) || fromIdx < 0) return;
        let toIdx = isBefore ? i : i + 1;
        if (fromIdx < toIdx) toIdx--;
        toIdx = Math.max(0, Math.min(state.deck.slides.length - 1, toIdx));
        reorderSlide(fromIdx, toIdx);
      });
      row.addEventListener('dragend', () => {
        clearDropMarks();
        state.dragSlideIdx = -1;
      });
      list.appendChild(row);
    });
  }

  function startFreeDrag(e, it, itemEl) {
    if (e.target.isContentEditable && document.activeElement === e.target) return;
    const scale = Math.max(0.15, state.currentScale || 1);
    const sx = e.clientX, sy = e.clientY;
    const ox = it.x || 0, oy = it.y || 0;
    const iw = Math.round(it.w || 200), ih = Math.round(it.h || 80);
    const slideEl = itemEl.closest('.ns-slide');
    const sl = currentSlide();
    const xTargets = [66, 640, 1214];
    const yTargets = [54, 360, 666];
    (sl?.freeItems || []).forEach((sib) => {
      if (sib.id === it.id) return;
      const sw = Math.round(sib.w || 200), sh = Math.round(sib.h || 80);
      xTargets.push(sib.x, sib.x + sw / 2, sib.x + sw);
      yTargets.push(sib.y, sib.y + sh / 2, sib.y + sh);
    });
    const clearGuides = () => slideEl?.querySelectorAll('.ns-smart-guide-v,.ns-smart-guide-h').forEach((g) => g.remove());
    const drawGuide = (axis, pos) => {
      if (!slideEl) return;
      const g = document.createElement('div');
      g.className = axis === 'v' ? 'ns-smart-guide-v' : 'ns-smart-guide-h';
      if (axis === 'v') g.style.left = `${Math.round(pos)}px`;
      else g.style.top = `${Math.round(pos)}px`;
      slideEl.appendChild(g);
    };
    const SNAP_TOL = 8;
    let moved = false;
    state.isPointerDragging = true;
    hideFloatTooltip();
    const move = (me) => {
      const dx = (me.clientX - sx) / scale;
      const dy = (me.clientY - sy) / scale;
      if (!moved && Math.hypot(dx, dy) > 2) { pushUndo(); moved = true; }
      if (!moved) return;
      let nx = Math.max(-100, Math.min(1240, ox + dx));
      let ny = Math.max(-60, Math.min(690, oy + dy));
      clearGuides();
      if (!me.altKey) {
        let bestX = null, bestDX = SNAP_TOL + 1;
        for (const anchor of [0, iw / 2, iw]) {
          for (const tx of xTargets) {
            const diff = tx - (nx + anchor);
            if (Math.abs(diff) < bestDX) { bestDX = Math.abs(diff); bestX = { nx: nx + diff, guide: tx }; }
          }
        }
        if (bestX) { nx = bestX.nx; drawGuide('v', bestX.guide); }
        let bestY = null, bestDY = SNAP_TOL + 1;
        for (const anchor of [0, ih / 2, ih]) {
          for (const ty of yTargets) {
            const diff = ty - (ny + anchor);
            if (Math.abs(diff) < bestDY) { bestDY = Math.abs(diff); bestY = { ny: ny + diff, guide: ty }; }
          }
        }
        if (bestY) { ny = bestY.ny; drawGuide('h', bestY.guide); }
      }
      it.x = Math.round(nx);
      it.y = Math.round(ny);
      itemEl.style.left = `${it.x}px`;
      itemEl.style.top = `${it.y}px`;
    };
    const up = () => {
      state.isPointerDragging = false;
      clearGuides();
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      if (moved) { saveState(); renderRail(); fitStageAndThumbs(); renderInspector(); }
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  function startFreeResize(e, it, itemEl, dir) {
    e.stopPropagation(); e.preventDefault();
    state.isPointerDragging = true;
    hideFloatTooltip();
    pushUndo();
    const scale = Math.max(0.15, state.currentScale || 1);
    const sx = e.clientX, sy = e.clientY;
    const ox = it.x || 0, oy = it.y || 0, ow = it.w || 200, oh = it.h || 80;
    const move = (me) => {
      const dx = (me.clientX - sx) / scale;
      const dy = (me.clientY - sy) / scale;
      let nx = ox, ny = oy, nw = ow, nh = oh;
      if (dir.includes('e')) nw = Math.max(36, ow + dx);
      if (dir.includes('s')) nh = Math.max(20, oh + dy);
      if (dir.includes('w')) { nw = Math.max(36, ow - dx); nx = ox + (ow - nw); }
      if (dir.includes('n')) { nh = Math.max(20, oh - dy); ny = oy + (oh - nh); }
      it.x = Math.round(nx); it.y = Math.round(ny);
      it.w = Math.round(nw); it.h = Math.round(nh);
      itemEl.style.left = `${it.x}px`; itemEl.style.top = `${it.y}px`;
      itemEl.style.width = `${it.w}px`; itemEl.style.height = `${it.h}px`;
    };
    const up = () => {
      state.isPointerDragging = false;
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      saveState(); renderAll();
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  function startFreeRotate(e, it, itemEl) {
    e.stopPropagation(); e.preventDefault();
    state.isPointerDragging = true;
    hideFloatTooltip();
    pushUndo();
    const rect = itemEl.getBoundingClientRect();
    const cx = rect.left + rect.width / 2;
    const cy = rect.top + rect.height / 2;
    const move = (me) => {
      let deg = Math.round((Math.atan2(me.clientY - cy, me.clientX - cx) * 180) / Math.PI + 90);
      if (me.shiftKey) deg = Math.round(deg / 15) * 15;
      it.rotate = ((deg % 360) + 360) % 360;
      itemEl.style.transform = `rotate(${it.rotate}deg)`;
    };
    const up = () => {
      state.isPointerDragging = false;
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      saveState(); renderInspector(); renderRail(); fitStageAndThumbs();
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  function attachBindDragPill(slideEl, node, path, isBox = false) {
    slideEl.querySelectorAll('.ns-bind-drag-pill, .ns-box-action-pill').forEach((el) => el.remove());
    const pill = document.createElement('div');
    pill.className = 'ns-bind-drag-pill';
    pill.textContent = '⋮⋮ 이동';
    const scale = Math.max(0.15, state.currentScale || 1);
    const sRect = slideEl.getBoundingClientRect();
    const nRect = node.getBoundingClientRect();
    const baseLeft = Math.max(4, Math.round((nRect.left - sRect.left) / scale));
    const baseTop = Math.max(4, Math.round((nRect.top - sRect.top) / scale - 26));
    pill.style.left = `${baseLeft}px`;
    pill.style.top = `${baseTop}px`;
    const syncActionPos = (actionBtn) => {
      if (!actionBtn) return;
      actionBtn.style.left = `${parseInt(pill.style.left, 10) + 64}px`;
      actionBtn.style.top = pill.style.top;
    };
    let actionBtn = null;
    if (isBox) {
      if (path === '__chartBox' || path === '__chartLeft' || path === '__chartRight') {
        actionBtn = document.createElement('button');
        actionBtn.type = 'button';
        actionBtn.className = 'ns-box-action-pill';
        actionBtn.textContent = '📊 데이터 편집';
        actionBtn.addEventListener('mousedown', (e) => e.stopPropagation());
        actionBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          openDataEditor(path === '__chartLeft' ? 'dualLeft' : (path === '__chartRight' ? 'dualRight' : 'slideChart'));
        });
      } else if (path === '__tableWrap' && currentSlide()?.type === 'table') {
        actionBtn = document.createElement('button');
        actionBtn.type = 'button';
        actionBtn.className = 'ns-box-action-pill';
        actionBtn.textContent = '+ 행 추가';
        actionBtn.addEventListener('mousedown', (e) => e.stopPropagation());
        actionBtn.addEventListener('click', (e) => { e.stopPropagation(); modTable('addRow'); });
      }
      if (actionBtn) { syncActionPos(actionBtn); slideEl.appendChild(actionBtn); }
    }
    pill.addEventListener('mousedown', (e) => {
      e.stopPropagation(); e.preventDefault();
      const st = ensureBindStyleObj(path);
      if (!st) return;
      state.isPointerDragging = true;
      hideFloatTooltip();
      pushUndo();
      const sx = e.clientX, sy = e.clientY;
      const odx = Number(st.dx) || 0, ody = Number(st.dy) || 0;
      const sc = (typeof st.scale === 'number' && st.scale > 0 && st.scale !== 1) ? st.scale : 1;
      const move = (me) => {
        st.dx = Math.round(odx + (me.clientX - sx) / scale);
        st.dy = Math.round(ody + (me.clientY - sy) / scale);
        node.style.transform = sc !== 1 ? `translate(${st.dx}px,${st.dy}px) scale(${sc})` : `translate(${st.dx}px,${st.dy}px)`;
        const nr = node.getBoundingClientRect();
        pill.style.left = `${Math.max(4, Math.round((nr.left - sRect.left) / scale))}px`;
        pill.style.top = `${Math.max(4, Math.round((nr.top - sRect.top) / scale - 26))}px`;
        syncActionPos(actionBtn);
      };
      const up = () => {
        state.isPointerDragging = false;
        window.removeEventListener('mousemove', move);
        window.removeEventListener('mouseup', up);
        saveState(); renderInspector(); renderRail(); fitStageAndThumbs();
      };
      window.addEventListener('mousemove', move);
      window.addEventListener('mouseup', up);
    });
    slideEl.appendChild(pill);
  }

  function renderStage() {
    const sizer = document.getElementById('hsStageSizer');
    const sl = currentSlide();
    if (!sizer || !sl) return;
    const selFreeId = state.selectedTarget?.kind === 'free' ? state.selectedTarget.id : null;
    const peState = state.pointEditMode && selFreeId ? { itemId: selFreeId, activeVertexIdx: state.activeVertexIdx } : null;
    sizer.innerHTML = R().renderSlideHtml(sl, state.deck, state.currentIdx, state.deck.slides.length, true, selFreeId, peState);

    const slideEl = sizer.querySelector('.ns-slide');
    if (slideEl) {
      // Blank canvas click clears selection
      slideEl.addEventListener('mousedown', (e) => {
        if (e.target === slideEl || e.target.classList.contains('ns-slide-content') || e.target.classList.contains('ns-cover-body')) {
          if (state.selectedTarget !== null || state.pointEditMode) {
            state.selectedTarget = null;
            state.pointEditMode = false;
            state.activeVertexIdx = -1;
            renderStage(); renderInspector(); syncRibbonValues(); fitStageAndThumbs();
          }
        }
      });

      // Template [data-bind] selection + inline text editing
      slideEl.querySelectorAll('[data-bind]').forEach((node) => {
        const path = node.dataset.bind;
        if (state.selectedTarget?.kind === 'bind' && state.selectedTarget.path === path) {
          node.classList.add('ns-bind-selected');
          requestAnimationFrame(() => attachBindDragPill(slideEl, node, path));
        }
        node.addEventListener('mousedown', (e) => {
          e.stopPropagation();
          if (state.selectedTarget?.kind !== 'bind' || state.selectedTarget.path !== path) {
            state.selectedTarget = { kind: 'bind', path };
            slideEl.querySelectorAll('.ns-bind-selected,.ns-box-selected').forEach((x) => x.classList.remove('ns-bind-selected', 'ns-box-selected'));
            slideEl.querySelectorAll('.ns-free-item.selected').forEach((x) => x.classList.remove('selected'));
            slideEl.querySelectorAll('.ns-rh, .ns-rot-handle').forEach((x) => x.remove());
            node.classList.add('ns-bind-selected');
            attachBindDragPill(slideEl, node, path, false);
            renderInspector();
            syncRibbonValues();
          }
        });
        node.addEventListener('input', () => {
          setByPath(sl, path, node.innerText);
          saveState();
          clearTimeout(state._thTimer);
          state._thTimer = setTimeout(() => { renderRail(); fitStageAndThumbs(); }, 260);
        });
      });

      // Template [data-box-el] selection (charts, tables, lines, dots, cards, arrows, funnel bars)
      slideEl.querySelectorAll('[data-box-el]').forEach((boxNode) => {
        const elId = boxNode.dataset.boxEl;
        if (state.selectedTarget?.kind === 'box' && state.selectedTarget.id === elId) {
          boxNode.classList.add('ns-box-selected');
          requestAnimationFrame(() => attachBindDragPill(slideEl, boxNode, elId, true));
        }
        boxNode.addEventListener('mousedown', (e) => {
          if (e.target.closest?.('[data-bind], [data-toggle-task]')) return;
          e.stopPropagation();
          if (state.selectedTarget?.kind !== 'box' || state.selectedTarget.id !== elId) {
            state.selectedTarget = { kind: 'box', id: elId };
            state.pointEditMode = false;
            state.activeVertexIdx = -1;
            slideEl.querySelectorAll('.ns-bind-selected,.ns-box-selected').forEach((x) => x.classList.remove('ns-bind-selected', 'ns-box-selected'));
            slideEl.querySelectorAll('.ns-free-item.selected').forEach((x) => x.classList.remove('selected'));
            slideEl.querySelectorAll('.ns-rh, .ns-rot-handle').forEach((x) => x.remove());
            boxNode.classList.add('ns-box-selected');
            attachBindDragPill(slideEl, boxNode, elId, true);
            renderInspector();
            syncRibbonValues();
          }
        });
      });

      // Freeform items: select, drag, resize, rotate, inline edit
      slideEl.querySelectorAll('.ns-free-item').forEach((itemEl) => {
        const id = itemEl.dataset.freeId;
        const it = getFreeItemById(id);
        if (!it) return;
        itemEl.addEventListener('mousedown', (e) => {
          if (
            e.target.classList.contains('ns-rh') ||
            e.target.classList.contains('ns-rot-handle') ||
            e.target.classList.contains('ns-pt-vertex') ||
            e.target.classList.contains('ns-pt-mid')
          ) return;
          e.stopPropagation();
          if (state.selectedTarget?.kind !== 'free' || state.selectedTarget.id !== id) {
            state.selectedTarget = { kind: 'free', id };
            state.pointEditMode = false;
            state.activeVertexIdx = -1;
            renderStage();
            renderInspector();
            syncRibbonValues();
            fitStageAndThumbs();
            const fresh = document.querySelector(`.ns-free-item[data-free-id="${id}"]`);
            if (fresh) startFreeDrag(e, it, fresh);
            return;
          }
          if (state.pointEditMode && it.type === 'shape') return;
          startFreeDrag(e, it, itemEl);
        });
        itemEl.querySelectorAll('.ns-rh').forEach((rh) => {
          rh.addEventListener('mousedown', (e) => startFreeResize(e, it, itemEl, rh.dataset.dir));
        });
        const rotH = itemEl.querySelector('.ns-rot-handle');
        if (rotH) rotH.addEventListener('mousedown', (e) => startFreeRotate(e, it, itemEl));
        itemEl.querySelectorAll('.ns-pt-vertex').forEach((vEl) => {
          const vIdx = Number(vEl.dataset.ptIdx);
          vEl.addEventListener('mousedown', (e) => {
            e.stopPropagation();
            e.preventDefault();
            state.activeVertexIdx = vIdx;
            itemEl.querySelectorAll('.ns-pt-vertex').forEach((x, xi) => x.classList.toggle('active', xi === vIdx));
            startVertexDrag(e, it, vIdx, itemEl, false);
          });
          vEl.addEventListener('dblclick', (e) => {
            e.stopPropagation();
            e.preventDefault();
            if (!Array.isArray(it.points) || !it.points[vIdx]) return;
            pushUndo();
            it.points[vIdx].curve = !it.points[vIdx].curve;
            state.activeVertexIdx = vIdx;
            saveState();
            renderAll();
          });
          vEl.addEventListener('contextmenu', (e) => {
            e.stopPropagation();
            e.preventDefault();
            state.activeVertexIdx = vIdx;
            deleteSelectedVertex();
          });
        });
        itemEl.querySelectorAll('.ns-pt-mid').forEach((mEl) => {
          const edgeIdx = Number(mEl.dataset.edgeIdx);
          mEl.addEventListener('mousedown', (e) => {
            e.stopPropagation();
            e.preventDefault();
            if (!Array.isArray(it.points) || it.points.length < 2) return;
            const n = it.points.length;
            const a = it.points[edgeIdx];
            const b = it.points[(edgeIdx + 1) % n];
            const newPt = {
              x: +(((Number(a.x) || 0) + (Number(b.x) || 0)) / 2).toFixed(2),
              y: +(((Number(a.y) || 0) + (Number(b.y) || 0)) / 2).toFixed(2),
              curve: Boolean(it.smooth),
            };
            pushUndo();
            const insertAt = edgeIdx + 1;
            it.points.splice(insertAt, 0, newPt);
            state.activeVertexIdx = insertAt;
            renderStage();
            fitStageAndThumbs();
            const freshItem = document.querySelector(`.ns-free-item[data-free-id="${it.id}"]`);
            if (freshItem) startVertexDrag(e, it, insertAt, freshItem, true);
          });
        });
        const txtEl = itemEl.querySelector('[data-free-text]');
        if (txtEl) {
          txtEl.addEventListener('mousedown', (e) => { if (document.activeElement === txtEl) e.stopPropagation(); });
          txtEl.addEventListener('input', () => {
            it.text = txtEl.innerText;
            saveState();
            clearTimeout(state._thTimer);
            state._thTimer = setTimeout(() => { renderRail(); fitStageAndThumbs(); }, 260);
          });
        }
        const chTitle = itemEl.querySelector('[data-free-chart-title]');
        if (chTitle) {
          chTitle.addEventListener('mousedown', (e) => { if (document.activeElement === chTitle) e.stopPropagation(); });
          chTitle.addEventListener('input', () => { it.chartTitle = chTitle.innerText; saveState(); });
        }
        if (it.type === 'chart') {
          itemEl.addEventListener('dblclick', (e) => {
            if (e.target.closest?.('[data-free-chart-title]')) return;
            e.stopPropagation();
            state.selectedTarget = { kind: 'free', id: it.id };
            openDataEditor('freeChart');
          });
        }
        itemEl.querySelectorAll('[data-free-tbl-cell]').forEach((cell) => {
          cell.addEventListener('mousedown', (e) => { if (document.activeElement === cell) e.stopPropagation(); });
          cell.addEventListener('input', () => {
            const parts = String(cell.dataset.freeTblCell || '').split(':');
            const rKey = parts[1];
            const ci = Number(parts[2]);
            if (rKey === 'h' && Array.isArray(it.headers)) it.headers[ci] = cell.innerText;
            else if (Array.isArray(it.rows) && it.rows[Number(rKey)]) it.rows[Number(rKey)][ci] = cell.innerText;
            saveState();
            clearTimeout(state._thTimer);
            state._thTimer = setTimeout(() => { renderRail(); fitStageAndThumbs(); }, 260);
          });
        });
      });

      // Double-click template chart box -> Mini-Excel Data Editor
      slideEl.querySelectorAll('.ns-chart-box').forEach((box, bi) => {
        box.addEventListener('dblclick', (e) => {
          e.stopPropagation();
          if (sl.type === 'dual_chart') openDataEditor(bi === 0 ? 'dualLeft' : 'dualRight');
          else if (sl.type === 'chart') openDataEditor('slideChart');
        });
      });

      // Checklist status toggle
      slideEl.querySelectorAll('[data-toggle-task]').forEach((btn) => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          const idx = Number(btn.dataset.toggleTask);
          const order = ['예정', '진행중', '완료'];
          const tk = sl.tasks && sl.tasks[idx];
          if (!tk) return;
          pushUndo();
          tk.status = order[(order.indexOf(tk.status) + 1) % order.length];
          saveState(); renderAll();
        });
      });

      // Template image_split / hero_image / photo_grid upload
      slideEl.querySelectorAll('[data-upload-img]').forEach((box) => {
        box.addEventListener('click', (e) => {
          e.stopPropagation();
          state.uploadSlotIdx = null;
          document.getElementById('hsImgUploadInput')?.click();
        });
      });
      slideEl.querySelectorAll('[data-upload-slot]').forEach((box) => {
        box.addEventListener('click', (e) => {
          e.stopPropagation();
          state.uploadSlotIdx = Number(box.dataset.uploadSlot);
          document.getElementById('hsImgUploadInput')?.click();
        });
      });
    }

    const notesEl = document.getElementById('hsNotesInput');
    if (notesEl) notesEl.value = sl.notes || '';
    if (slideEl && state.drawMode) mountDrawOverlay(slideEl);
  }

  function renderInspector() {
    const el = document.getElementById('hsInspector');
    const sl = currentSlide();
    if (!el || !sl) return;
    const FONT_OPTS = [
      ["'Pretendard','Malgun Gothic',sans-serif", 'Pretendard'],
      ["'Malgun Gothic',sans-serif", '맑은 고딕'],
      ["'Batang',serif", '바탕체'],
      ["Arial,sans-serif", 'Arial'],
      ["Consolas,monospace", 'Consolas'],
    ];

    // CASE 1: Freeform item selected
    if (state.selectedTarget?.kind === 'free') {
      const it = getSelectedFree();
      if (!it) { state.selectedTarget = null; return renderInspector(); }
      const typeNames = { text: '텍스트 상자', rect: '사각형 도형', roundRect: '둥근 사각형', circle: '원 / 타원', arrow: '화살표', line: '직선', callout: '말풍선', pin: '주석 핀 (ⓘ)', shape: '벡터 도형', chart: '자유 그래프', table: '자유 표', icon: '벡터 아이콘', kpiBadge: 'KPI / 게이지', image: '이미지' };
      const curTip = normalizeTipObj(it.tooltip);
      const isShapeEditable = ['shape', 'rect', 'roundRect', 'circle', 'arrow', 'callout', 'line'].includes(it.type);
      const shapeLabel = (it.type === 'shape' && it.shapePreset && it.shapePreset !== 'custom')
        ? (C().getShapePreset(it.shapePreset).name || '벡터 도형')
        : (it.type === 'shape' ? '자유 도형' : (typeNames[it.type] || '자유 개체'));
      const shapeControlSec = isShapeEditable ? `
        <div class="hs-insp-sec">
          <div class="hs-insp-title">도형 모양 · 자유 변형</div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn ${state.pointEditMode ? 'primary' : ''}" style="justify-content:center;" onclick="NewtHtmlSlides.togglePointEditMode()">${state.pointEditMode ? '✓ 점 편집 완료' : '✦ 점 편집'}</button>
            <button type="button" class="hs-btn" style="justify-content:center;" onclick="NewtHtmlSlides.openShapeGallery('convert')">모양 바꾸기(36종)</button>
          </div>
          ${it.type === 'shape' ? `
            ${state.pointEditMode ? `
              <div style="font-size:11px;color:#4338ca;background:#eef2ff;padding:7px 9px;border-radius:8px;line-height:1.45;">
                꼭짓점을 끌어 변형하고, 변 위의 <b>+</b>로 점을 추가하세요. 점 더블클릭: 곡선/각짐 · 우클릭/Delete: 삭제
              </div>
              <div class="hs-insp-grid2">
                <button type="button" class="hs-btn" onclick="NewtHtmlSlides.toggleVertexCurve()">선택 점 곡선/각짐</button>
                <button type="button" class="hs-btn" style="color:#b91c1c;" onclick="NewtHtmlSlides.deleteSelectedVertex()">선택 점 삭제</button>
              </div>
            ` : ''}
            <div class="hs-insp-grid2">
              <button type="button" class="hs-btn ${it.smooth ? 'primary' : ''}" onclick="NewtHtmlSlides.toggleShapeSmooth()">곡선화 ${it.smooth ? 'ON' : 'OFF'}</button>
              <button type="button" class="hs-btn" onclick="NewtHtmlSlides.toggleShapeClosed()">${it.closed === false ? '열린 선' : '닫힌 도형'}</button>
              <button type="button" class="hs-btn" onclick="NewtHtmlSlides.flipSelectedShape('h')">좌우 반전</button>
              <button type="button" class="hs-btn" onclick="NewtHtmlSlides.flipSelectedShape('v')">상하 반전</button>
            </div>
            <select class="hs-insp-select" onchange="NewtHtmlSlides.setShapeDash(this.value)">
              <option value="" ${!it.strokeDash ? 'selected' : ''}>테두리: 실선</option>
              <option value="10 6" ${it.strokeDash === '10 6' ? 'selected' : ''}>테두리: 점선</option>
              <option value="3 5" ${it.strokeDash === '3 5' ? 'selected' : ''}>테두리: 도트</option>
            </select>
            ${it.closed === false ? `
              <div class="hs-insp-grid2">
                <button type="button" class="hs-btn ${it.arrowStart ? 'primary' : ''}" onclick="NewtHtmlSlides.toggleShapeArrow('start')">시작 화살촉</button>
                <button type="button" class="hs-btn ${it.arrowEnd ? 'primary' : ''}" onclick="NewtHtmlSlides.toggleShapeArrow('end')">끝 화살촉</button>
              </div>
            ` : ''}
          ` : ''}
        </div>` : '';
      const fOpts = FONT_OPTS.map(([v, l]) => `<option value="${esc(v)}" ${(it.fontFamily || '') === v ? 'selected' : ''}>${l}</option>`).join('');
      let extra = '';
      if (it.type === 'chart') {
        const hlOpts = ['<option value="-1">전체 컬러 (기본)</option>']
          .concat((it.labels || []).map((l, i) => `<option value="${i}" ${it.highlightIdx === i ? 'selected' : ''}>강조: ${esc(l)}</option>`))
          .join('');
        extra = `<div class="hs-insp-sec">
          <div class="hs-insp-title">그래프 유형 · 데이터</div>
          <button type="button" class="hs-btn primary" style="justify-content:center;" onclick="NewtHtmlSlides.openDataEditor('freeChart')">📊 표로 데이터 편집 / 엑셀 복붙</button>
          <div class="hs-seg">
            ${[['bar', '막대'], ['hbar', '가로'], ['line', '선'], ['donut', '도넛']].map(([k, lbl]) =>
              `<button type="button" class="${(it.chartType || 'bar') === k ? 'active' : ''}" onclick="NewtHtmlSlides.updateFreeProp('chartType','${k}')">${lbl}</button>`
            ).join('')}
          </div>
          <label class="hs-insp-lbl">컨설팅 스포트라이트 강조</label>
          <select class="hs-insp-select" onchange="NewtHtmlSlides.updateFreeProp('highlightIdx',Number(this.value))">${hlOpts}</select>
          <label class="hs-insp-lbl">그래프 제목</label>
          <input class="hs-insp-input" value="${esc(it.chartTitle || '')}" onchange="NewtHtmlSlides.updateFreeProp('chartTitle',this.value)"/>
          <label class="hs-insp-lbl">항목 (쉼표 구분)</label>
          <input class="hs-insp-input" value="${esc((it.labels || []).join(', '))}" onchange="NewtHtmlSlides.updateFreeChartCsv('labels',this.value)"/>
          <label class="hs-insp-lbl">값 (쉼표 구분)</label>
          <input class="hs-insp-input" value="${esc((it.values || []).join(', '))}" onchange="NewtHtmlSlides.updateFreeChartCsv('values',this.value)"/>
          <label class="hs-insp-lbl">단위</label>
          <input class="hs-insp-input" value="${esc(it.unit || '')}" onchange="NewtHtmlSlides.updateFreeProp('unit',this.value)"/>
        </div>`;
      } else if (it.type === 'table') {
        const colOpts = (it.headers || []).map((h, i) => `<option value="${i}" ${it.highlightCol === i ? 'selected' : ''}>${i + 1}열: ${esc(String(h).slice(0, 10))}</option>`).join('');
        extra = `<div class="hs-insp-sec">
          <div class="hs-insp-title">자유 표 편집</div>
          <button type="button" class="hs-btn primary" style="justify-content:center;" onclick="NewtHtmlSlides.openDataEditor('freeTable')">📊 엑셀 표 붙여넣기 / 편집</button>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modFreeTable('addRow')">+ 행 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modFreeTable('delRow')">- 행 삭제</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modFreeTable('addCol')">+ 열 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modFreeTable('delCol')">- 열 삭제</button>
          </div>
          <label class="hs-insp-lbl">강조 열</label>
          <select class="hs-insp-select" onchange="NewtHtmlSlides.updateFreeProp('highlightCol',Number(this.value))"><option value="-1" ${it.highlightCol === -1 ? 'selected' : ''}>강조 없음</option>${colOpts}</select>
          <label class="hs-tip-check-row" style="font-size:11.5px;"><input type="checkbox" ${it.striped !== false ? 'checked' : ''} onchange="NewtHtmlSlides.updateFreeProp('striped',this.checked)"/> 줄무늬 배경</label>
        </div>`;
      } else if (it.type === 'icon') {
        extra = `<div class="hs-insp-sec">
          <div class="hs-insp-title">아이콘 설정</div>
          <button type="button" class="hs-btn primary" style="justify-content:center;" onclick="NewtHtmlSlides.openIconGallery()">✦ 아이콘 바꾸기 (48종)</button>
        </div>`;
      } else if (it.type === 'kpiBadge') {
        extra = `<div class="hs-insp-sec">
          <div class="hs-insp-title">KPI · 게이지 위젯</div>
          <div class="hs-seg">
            <button type="button" class="${(it.widgetStyle || 'progress') === 'progress' ? 'active' : ''}" onclick="NewtHtmlSlides.updateFreeProp('widgetStyle','progress')">진행률 바</button>
            <button type="button" class="${it.widgetStyle === 'trend' ? 'active' : ''}" onclick="NewtHtmlSlides.updateFreeProp('widgetStyle','trend')">증감 배지</button>
          </div>
          <label class="hs-insp-lbl">지표 이름</label>
          <input class="hs-insp-input" value="${esc(it.label || '')}" onchange="NewtHtmlSlides.updateFreeProp('label',this.value)"/>
          ${(it.widgetStyle || 'progress') === 'progress' ? `
            <label class="hs-insp-lbl">달성률 (%): ${it.percent ?? 80}%</label>
            <input type="range" min="0" max="100" value="${it.percent ?? 80}" style="width:100%;" onchange="NewtHtmlSlides.updateFreeProp('percent',Number(this.value))"/>
          ` : `
            <div class="hs-insp-grid2">
              <div><label class="hs-insp-lbl">수치</label><input class="hs-insp-input" value="${esc(it.value || '')}" onchange="NewtHtmlSlides.updateFreeProp('value',this.value)"/></div>
              <div><label class="hs-insp-lbl">증감 배지</label><input class="hs-insp-input" value="${esc(it.delta || '')}" onchange="NewtHtmlSlides.updateFreeProp('delta',this.value)"/></div>
            </div>
          `}
        </div>`;
      } else if (it.type === 'image') {
        extra = `<div class="hs-insp-sec">
          <div class="hs-insp-title">이미지 설정</div>
          <button type="button" class="hs-btn primary" style="justify-content:center;" onclick="NewtHtmlSlides.triggerFreeImageUpload(true)">이미지 파일 교체</button>
          <div class="hs-seg">
            <button type="button" class="${(it.fit || 'contain') === 'contain' ? 'active' : ''}" onclick="NewtHtmlSlides.updateFreeProp('fit','contain')">맞춤(contain)</button>
            <button type="button" class="${it.fit === 'cover' ? 'active' : ''}" onclick="NewtHtmlSlides.updateFreeProp('fit','cover')">채움(cover)</button>
          </div>
          <input class="hs-insp-input" placeholder="이미지 URL 입력" value="${esc(it.imageUrl && !it.imageUrl.startsWith('data:') ? it.imageUrl : '')}" onchange="NewtHtmlSlides.updateFreeProp('imageUrl',this.value)"/>
        </div>`;
      }

      el.innerHTML = `
        <div class="hs-insp-sec">
          <button type="button" class="hs-btn" style="align-self:flex-start;height:26px;font-size:11px;" onclick="NewtHtmlSlides.clearSelection()">← 슬라이드 설정</button>
          <div style="font-size:14px;font-weight:800;color:#4f46e5;">${esc(shapeLabel)}</div>
        </div>
        ${['chart', 'table', 'icon', 'kpiBadge'].includes(it.type) ? extra : ''}
        ${shapeControlSec}
        <div class="hs-insp-sec">
          <div class="hs-insp-title">위치 · 크기 · 회전</div>
          <div class="hs-insp-grid2">
            <div><label class="hs-insp-lbl">가로 X</label><input type="number" class="hs-insp-input" value="${Math.round(it.x || 0)}" onchange="NewtHtmlSlides.updateFreeProp('x',Number(this.value))"/></div>
            <div><label class="hs-insp-lbl">세로 Y</label><input type="number" class="hs-insp-input" value="${Math.round(it.y || 0)}" onchange="NewtHtmlSlides.updateFreeProp('y',Number(this.value))"/></div>
            <div><label class="hs-insp-lbl">너비 W</label><input type="number" class="hs-insp-input" value="${Math.round(it.w || 200)}" onchange="NewtHtmlSlides.updateFreeProp('w',Number(this.value))"/></div>
            <div><label class="hs-insp-lbl">높이 H</label><input type="number" class="hs-insp-input" value="${Math.round(it.h || 80)}" onchange="NewtHtmlSlides.updateFreeProp('h',Number(this.value))"/></div>
            <div><label class="hs-insp-lbl">회전 °</label><input type="number" class="hs-insp-input" value="${Math.round(it.rotate || 0)}" onchange="NewtHtmlSlides.updateFreeProp('rotate',Number(this.value))"/></div>
            <div><label class="hs-insp-lbl">투명도 %</label><input type="number" min="10" max="100" class="hs-insp-input" value="${Math.round((it.opacity ?? 1) * 100)}" onchange="NewtHtmlSlides.updateFreeProp('opacity',Math.max(0.1,Math.min(1,Number(this.value)/100)))"/></div>
          </div>
        </div>
        ${['chart', 'table', 'icon', 'kpiBadge'].includes(it.type) ? '' : extra}
        <div class="hs-insp-sec">
          <div class="hs-insp-title">글꼴 · 색상 · 테두리</div>
          <select class="hs-insp-select" onchange="NewtHtmlSlides.applyStyleProp('fontFamily',this.value)">${fOpts}</select>
          <div class="hs-insp-grid2">
            <div><label class="hs-insp-lbl">글자 크기</label><input type="number" class="hs-insp-input" value="${it.fontSize || 20}" onchange="NewtHtmlSlides.applyStyleProp('fontSize',Number(this.value))"/></div>
            <div><label class="hs-insp-lbl">테두리 두께</label><input type="number" min="0" max="12" class="hs-insp-input" value="${it.borderWidth || 0}" onchange="NewtHtmlSlides.updateFreeProp('borderWidth',Number(this.value))"/></div>
            <div><label class="hs-insp-lbl">글자 색</label><input type="color" class="hs-insp-color" value="${it.color && it.color.startsWith('#') ? it.color : '#0f172a'}" onchange="NewtHtmlSlides.applyStyleProp('color',this.value)"/></div>
            <div><label class="hs-insp-lbl">채우기 색</label><input type="color" class="hs-insp-color" value="${it.bg && it.bg.startsWith('#') ? it.bg : '#eef2ff'}" onchange="NewtHtmlSlides.applyStyleProp('bg',this.value)"/></div>
            <div><label class="hs-insp-lbl">테두리 색</label><input type="color" class="hs-insp-color" value="${it.borderColor && it.borderColor.startsWith('#') ? it.borderColor : '#4f46e5'}" onchange="NewtHtmlSlides.updateFreeProp('borderColor',this.value)"/></div>
            <div><label class="hs-insp-lbl">모서리 둥글기</label><input type="number" min="0" max="80" class="hs-insp-input" value="${it.borderRadius || 0}" onchange="NewtHtmlSlides.updateFreeProp('borderRadius',Number(this.value))"/></div>
          </div>
          <div class="hs-insp-row">
            <button type="button" class="hs-btn" style="flex:1;justify-content:center;" onclick="NewtHtmlSlides.toggleStyleFlag('bold')"><b>B</b></button>
            <button type="button" class="hs-btn" style="flex:1;justify-content:center;" onclick="NewtHtmlSlides.toggleStyleFlag('italic')"><i>I</i></button>
            <button type="button" class="hs-btn" style="flex:1;justify-content:center;" onclick="NewtHtmlSlides.toggleStyleFlag('underline')"><u>U</u></button>
            <button type="button" class="hs-btn" style="flex:1;justify-content:center;" onclick="NewtHtmlSlides.applyStyleProp('bg','transparent')">투명</button>
          </div>
        </div>
        <div class="hs-insp-sec">
          <div class="hs-insp-title">호버 주석 (마우스 툴팁)</div>
          <input id="hsInspTipTitle" class="hs-insp-input" placeholder="주석 제목 (선택)" value="${esc(curTip.title)}" onchange="NewtHtmlSlides.setSelectedTooltip(this.value, document.getElementById('hsInspTipBody')?.value || '')"/>
          <textarea id="hsInspTipBody" class="hs-insp-textarea" style="min-height:66px;" placeholder="마우스를 올리면 표시될 설명..." onchange="NewtHtmlSlides.setSelectedTooltip(document.getElementById('hsInspTipTitle')?.value || '', this.value)">${esc(curTip.body)}</textarea>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" style="color:#b91c1c;" onclick="NewtHtmlSlides.clearSelectedTooltip()">주석 삭제</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.openTooltipSettings()">툴팁 설정</button>
          </div>
        </div>
        <div class="hs-insp-sec">
          <div class="hs-insp-title">정렬 · 순서 · 관리</div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.reorderSelectedFree('front')">맨 앞으로</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.reorderSelectedFree('back')">맨 뒤로</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.alignSelectedFree('center')">가로 중앙</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.alignSelectedFree('middle')">세로 중앙</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.duplicateSelectedFree()">복제</button>
            <button type="button" class="hs-btn" style="color:#b91c1c;" onclick="NewtHtmlSlides.deleteSelectedFree()">삭제</button>
          </div>
        </div>
      `;
      return;
    }

    // CASE 2: Template [data-bind] element selected
    if (state.selectedTarget?.kind === 'bind') {
      const path = state.selectedTarget.path;
      const st = sl.elStyles?.[path] || {};
      const curTip = normalizeTipObj(st.tooltip);
      const fOpts = FONT_OPTS.map(([v, l]) => `<option value="${esc(v)}" ${(st.fontFamily || '') === v ? 'selected' : ''}>${l}</option>`).join('');
      el.innerHTML = `
        <div class="hs-insp-sec">
          <button type="button" class="hs-btn" style="align-self:flex-start;height:26px;font-size:11px;" onclick="NewtHtmlSlides.clearSelection()">← 슬라이드 설정</button>
          <div style="font-size:13.5px;font-weight:800;color:#4f46e5;">템플릿 요소 서식 · 위치</div>
          <span style="font-size:11px;color:#64748b;">슬라이드 위 파란색 <b>⋮⋮ 이동</b> 손잡이를 끌어 자유롭게 이동할 수 있습니다.</span>
        </div>
        <div class="hs-insp-sec">
          <div class="hs-insp-title">글꼴 · 크기 · 색상</div>
          <select class="hs-insp-select" onchange="NewtHtmlSlides.applyStyleProp('fontFamily',this.value)">${fOpts}</select>
          <div class="hs-insp-grid2">
            <div><label class="hs-insp-lbl">글자 크기 (px)</label><input type="number" class="hs-insp-input" placeholder="기본" value="${st.fontSize || ''}" onchange="NewtHtmlSlides.applyStyleProp('fontSize',Number(this.value))"/></div>
            <div><label class="hs-insp-lbl">정렬</label>
              <select class="hs-insp-select" onchange="NewtHtmlSlides.applyStyleProp('align',this.value)">
                <option value="">기본</option>
                <option value="left" ${st.align === 'left' ? 'selected' : ''}>왼쪽</option>
                <option value="center" ${st.align === 'center' ? 'selected' : ''}>가운데</option>
                <option value="right" ${st.align === 'right' ? 'selected' : ''}>오른쪽</option>
              </select>
            </div>
            <div><label class="hs-insp-lbl">글자 색</label><input type="color" class="hs-insp-color" value="${st.color || '#0f172a'}" onchange="NewtHtmlSlides.applyStyleProp('color',this.value)"/></div>
            <div><label class="hs-insp-lbl">배경 색</label><input type="color" class="hs-insp-color" value="${st.bg && st.bg !== 'transparent' ? st.bg : '#fef08a'}" onchange="NewtHtmlSlides.applyStyleProp('bg',this.value)"/></div>
          </div>
          <div class="hs-insp-row">
            <button type="button" class="hs-btn" style="flex:1;justify-content:center;" onclick="NewtHtmlSlides.toggleStyleFlag('bold')"><b>B</b></button>
            <button type="button" class="hs-btn" style="flex:1;justify-content:center;" onclick="NewtHtmlSlides.toggleStyleFlag('italic')"><i>I</i></button>
            <button type="button" class="hs-btn" style="flex:1;justify-content:center;" onclick="NewtHtmlSlides.toggleStyleFlag('underline')"><u>U</u></button>
            <button type="button" class="hs-btn" style="flex:1;justify-content:center;" onclick="NewtHtmlSlides.applyStyleProp('bg','transparent')">투명</button>
          </div>
        </div>
        <div class="hs-insp-sec">
          <div class="hs-insp-title">호버 주석 (마우스 툴팁)</div>
          <input id="hsInspTipTitle" class="hs-insp-input" placeholder="주석 제목 (선택)" value="${esc(curTip.title)}" onchange="NewtHtmlSlides.setSelectedTooltip(this.value, document.getElementById('hsInspTipBody')?.value || '')"/>
          <textarea id="hsInspTipBody" class="hs-insp-textarea" style="min-height:66px;" placeholder="마우스를 올리면 표시될 설명..." onchange="NewtHtmlSlides.setSelectedTooltip(document.getElementById('hsInspTipTitle')?.value || '', this.value)">${esc(curTip.body)}</textarea>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" style="color:#b91c1c;" onclick="NewtHtmlSlides.clearSelectedTooltip()">주석 삭제</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.openTooltipSettings()">툴팁 설정</button>
          </div>
        </div>
        <div class="hs-insp-sec">
          <div class="hs-insp-title">위치 오프셋</div>
          <div class="hs-insp-grid2">
            <div><label class="hs-insp-lbl">가로 X (px)</label><input type="number" class="hs-insp-input" value="${st.dx || 0}" onchange="NewtHtmlSlides.applyStyleProp('dx',Number(this.value))"/></div>
            <div><label class="hs-insp-lbl">세로 Y (px)</label><input type="number" class="hs-insp-input" value="${st.dy || 0}" onchange="NewtHtmlSlides.applyStyleProp('dy',Number(this.value))"/></div>
          </div>
          <button type="button" class="hs-btn" style="justify-content:center;" onclick="NewtHtmlSlides.resetSelectedBindStyle()">위치 · 서식 초기화</button>
        </div>
      `;
      return;
    }

    // CASE 2b: Template [data-box-el] element selected (charts, tables, lines, dots, cards, arrows)
    if (state.selectedTarget?.kind === 'box') {
      const id = state.selectedTarget.id;
      const st = sl.elStyles?.[id] || {};
      const curTip = normalizeTipObj(st.tooltip);
      const isChartBox = id === '__chartBox' || id === '__chartLeft' || id === '__chartRight';
      const isTableBox = id === '__tableWrap';
      const isLineBox = id === '__tlLine' || id === '__coverRule';
      const isDotBox = id.startsWith('__tlDot_');
      const isArrowBox = id.startsWith('__procArrow_');
      const label = isChartBox ? '템플릿 차트'
        : (isTableBox ? '템플릿 표'
          : (id === '__tlLine' ? '타임라인 가로선'
            : (id === '__coverRule' ? '강조 선'
              : (isDotBox ? `타임라인 점 (${Number(id.split('_')[3] || 0) + 1}번)`
                : (isArrowBox ? '프로세스 화살표'
                  : (id.startsWith('__funnelBar_') ? '퍼널 막대' : '템플릿 카드'))))));
      let specificSec = '';
      if (isChartBox) {
        const deTarget = id === '__chartLeft' ? 'dualLeft' : (id === '__chartRight' ? 'dualRight' : 'slideChart');
        const cObj = id === '__chartLeft' ? (sl.leftChart || {}) : (id === '__chartRight' ? (sl.rightChart || {}) : sl);
        const hlOpts = ['<option value="-1">전체 컬러</option>']
          .concat((cObj.labels || []).map((l, i) => `<option value="${i}" ${cObj.highlightIdx === i ? 'selected' : ''}>강조: ${esc(l)}</option>`))
          .join('');
        specificSec = `<div class="hs-insp-sec">
          <div class="hs-insp-title">차트 유형 · 데이터</div>
          <button type="button" class="hs-btn primary" style="justify-content:center;" onclick="NewtHtmlSlides.openDataEditor('${deTarget}')">📊 미니 엑셀 표로 편집</button>
          <div class="hs-seg">
            ${[['bar', '막대'], ['hbar', '가로'], ['line', '선'], ['donut', '도넛']].map(([k, lbl]) => {
              const fn = id === '__chartLeft' ? `NewtHtmlSlides.updateDualChart('leftChart','chartType','${k}')`
                : (id === '__chartRight' ? `NewtHtmlSlides.updateDualChart('rightChart','chartType','${k}')`
                  : `NewtHtmlSlides.updateSlideField('chartType','${k}')`);
              return `<button type="button" class="${(cObj.chartType || 'bar') === k ? 'active' : ''}" onclick="${fn}">${lbl}</button>`;
            }).join('')}
          </div>
          ${id === '__chartBox' ? `
            <label class="hs-insp-lbl">스포트라이트 강조</label>
            <select class="hs-insp-select" onchange="NewtHtmlSlides.updateSlideField('highlightIdx',Number(this.value))">${hlOpts}</select>
          ` : ''}
        </div>`;
      } else if (isTableBox && sl.type === 'table') {
        const colOpts = (sl.headers || []).map((h, i) => `<option value="${i}" ${sl.highlightCol === i ? 'selected' : ''}>${i + 1}열: ${esc(String(h).slice(0, 10))}</option>`).join('');
        specificSec = `<div class="hs-insp-sec">
          <div class="hs-insp-title">표 구조 편집</div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('addRow')">+ 행 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('delRow')">- 행 삭제</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('addCol')">+ 열 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('delCol')">- 열 삭제</button>
          </div>
          <label class="hs-insp-lbl">강조 열</label>
          <select class="hs-insp-select" onchange="NewtHtmlSlides.updateSlideField('highlightCol',Number(this.value))"><option value="-1" ${sl.highlightCol === -1 ? 'selected' : ''}>강조 없음</option>${colOpts}</select>
        </div>`;
      } else if (isTableBox && sl.type === 'checklist') {
        specificSec = `<div class="hs-insp-sec">
          <div class="hs-insp-title">행 관리</div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('tasks','add')">+ 행 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('tasks','del')">- 마지막 삭제</button>
          </div>
        </div>`;
      }
      el.innerHTML = `
        <div class="hs-insp-sec">
          <button type="button" class="hs-btn" style="align-self:flex-start;height:26px;font-size:11px;" onclick="NewtHtmlSlides.clearSelection()">← 슬라이드 설정</button>
          <div style="font-size:14px;font-weight:800;color:#4f46e5;">${esc(label)}</div>
          <span style="font-size:11px;color:#64748b;">슬라이드 위 <b>⋮⋮ 이동</b> 손잡이를 끌어 위치를 조정할 수 있습니다.</span>
        </div>
        ${specificSec}
        <div class="hs-insp-sec">
          <div class="hs-insp-title">색상 · 크기 · 두께</div>
          <div class="hs-insp-grid2">
            <div><label class="hs-insp-lbl">${isArrowBox ? '화살표 색' : (isLineBox ? '선 색' : (isDotBox ? '점 색' : '채우기 색'))}</label><input type="color" class="hs-insp-color" value="${(isArrowBox ? st.color : st.bg)?.startsWith('#') ? (isArrowBox ? st.color : st.bg) : getActiveTheme().accent}" onchange="NewtHtmlSlides.applyStyleProp('${isArrowBox ? 'color' : 'bg'}',this.value)"/></div>
            <div><label class="hs-insp-lbl">테두리 색</label><input type="color" class="hs-insp-color" value="${st.borderColor && st.borderColor.startsWith('#') ? st.borderColor : getActiveTheme().primary}" onchange="NewtHtmlSlides.applyStyleProp('borderColor',this.value)"/></div>
            ${isLineBox ? `<div><label class="hs-insp-lbl">선 두께 (px)</label><input type="number" min="2" max="28" class="hs-insp-input" value="${st.heightPx || 4}" onchange="NewtHtmlSlides.applyStyleProp('heightPx',Number(this.value))"/></div>` : ''}
            ${isDotBox ? `<div><label class="hs-insp-lbl">점 크기 (px)</label><input type="number" min="12" max="44" class="hs-insp-input" value="${st.sizePx || 18}" onchange="NewtHtmlSlides.applyStyleProp('sizePx',Number(this.value))"/></div>` : ''}
            ${(!isLineBox && !isDotBox) ? `<div><label class="hs-insp-lbl">테두리 두께</label><input type="number" min="0" max="10" class="hs-insp-input" value="${st.borderWidth || 0}" onchange="NewtHtmlSlides.applyStyleProp('borderWidth',Number(this.value))"/></div>` : ''}
            <div><label class="hs-insp-lbl">투명도 %</label><input type="number" min="10" max="100" class="hs-insp-input" value="${Math.round((st.opacity ?? 1) * 100)}" onchange="NewtHtmlSlides.applyStyleProp('opacity',Math.max(0.1,Math.min(1,Number(this.value)/100)))"/></div>
          </div>
          ${(!isLineBox && !isDotBox) ? `
            <label class="hs-insp-lbl">크기 배율: ${Math.round((st.scale || 1) * 100)}%</label>
            <input type="range" min="70" max="140" value="${Math.round((st.scale || 1) * 100)}" style="width:100%;" onchange="NewtHtmlSlides.applyStyleProp('scale',Number(this.value)/100)"/>
          ` : ''}
        </div>
        <div class="hs-insp-sec">
          <div class="hs-insp-title">위치 오프셋</div>
          <div class="hs-insp-grid2">
            <div><label class="hs-insp-lbl">가로 X (px)</label><input type="number" class="hs-insp-input" value="${st.dx || 0}" onchange="NewtHtmlSlides.applyStyleProp('dx',Number(this.value))"/></div>
            <div><label class="hs-insp-lbl">세로 Y (px)</label><input type="number" class="hs-insp-input" value="${st.dy || 0}" onchange="NewtHtmlSlides.applyStyleProp('dy',Number(this.value))"/></div>
          </div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.resetSelectedBindStyle()">초기화</button>
            <button type="button" class="hs-btn" style="color:#b91c1c;" onclick="NewtHtmlSlides.hideSelectedBox()">숨기기 (삭제)</button>
          </div>
        </div>
        <div class="hs-insp-sec">
          <div class="hs-insp-title">호버 주석 (마우스 툴팁)</div>
          <input id="hsInspTipTitle" class="hs-insp-input" placeholder="주석 제목 (선택)" value="${esc(curTip.title)}" onchange="NewtHtmlSlides.setSelectedTooltip(this.value, document.getElementById('hsInspTipBody')?.value || '')"/>
          <textarea id="hsInspTipBody" class="hs-insp-textarea" style="min-height:60px;" placeholder="마우스를 올리면 표시될 설명..." onchange="NewtHtmlSlides.setSelectedTooltip(document.getElementById('hsInspTipTitle')?.value || '', this.value)">${esc(curTip.body)}</textarea>
          <button type="button" class="hs-btn" style="color:#b91c1c;" onclick="NewtHtmlSlides.clearSelectedTooltip()">주석 삭제</button>
        </div>
      `;
      return;
    }

    // CASE 3: Slide Settings
    const def = C().getTypeDef(sl.type);
    let contextual = '';
    if (sl.type === 'chart') {
      const hlOpts = ['<option value="-1">전체 컬러 (기본)</option>']
        .concat((sl.labels || []).map((l, i) => `<option value="${i}" ${sl.highlightIdx === i ? 'selected' : ''}>강조: ${esc(l)}</option>`))
        .join('');
      contextual = `
        <div class="hs-insp-sec">
          <div class="hs-insp-title">차트 유형 · 데이터</div>
          <button type="button" class="hs-btn primary" style="justify-content:center;" onclick="NewtHtmlSlides.openDataEditor('slideChart')">📊 미니 엑셀 표로 편집</button>
          <div class="hs-seg">
            ${[['bar', '막대'], ['hbar', '가로'], ['line', '선'], ['donut', '도넛']].map(([k, lbl]) =>
              `<button type="button" class="${(sl.chartType || 'bar') === k ? 'active' : ''}" onclick="NewtHtmlSlides.updateSlideField('chartType','${k}')">${lbl}</button>`
            ).join('')}
          </div>
          <label class="hs-insp-lbl">스포트라이트 강조</label>
          <select class="hs-insp-select" onchange="NewtHtmlSlides.updateSlideField('highlightIdx',Number(this.value))">${hlOpts}</select>
          <label class="hs-insp-lbl">항목 (쉼표 구분)</label>
          <input class="hs-insp-input" value="${esc((sl.labels || []).join(', '))}" onchange="NewtHtmlSlides.updateChartCsv('labels',this.value)"/>
          <label class="hs-insp-lbl">값 (쉼표 구분)</label>
          <input class="hs-insp-input" value="${esc((sl.values || []).join(', '))}" onchange="NewtHtmlSlides.updateChartCsv('values',this.value)"/>
          <label class="hs-insp-lbl">단위</label>
          <input class="hs-insp-input" value="${esc(sl.unit || '')}" onchange="NewtHtmlSlides.updateSlideField('unit',this.value)"/>
        </div>`;
    } else if (sl.type === 'table') {
      const colOpts = (sl.headers || []).map((h, i) => `<option value="${i}" ${sl.highlightCol === i ? 'selected' : ''}>${i + 1}열: ${esc(h.slice(0, 10))}</option>`).join('');
      contextual = `<div class="hs-insp-sec">
        <div class="hs-insp-title">표 구조 편집</div>
        <div class="hs-insp-grid2">
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('addRow')">+ 행 추가</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('delRow')">- 행 삭제</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('addCol')">+ 열 추가</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('delCol')">- 열 삭제</button>
        </div>
        <label class="hs-insp-lbl">강조 열</label>
        <select class="hs-insp-select" onchange="NewtHtmlSlides.updateSlideField('highlightCol',Number(this.value))"><option value="-1" ${sl.highlightCol === -1 ? 'selected' : ''}>강조 없음</option>${colOpts}</select>
      </div>`;
    } else if (['kpi', 'agenda', 'process', 'timeline', 'checklist'].includes(sl.type)) {
      const map = { kpi: 'metrics', agenda: 'items', process: 'steps', timeline: 'milestones', checklist: 'tasks' };
      const field = map[sl.type];
      contextual = `<div class="hs-insp-sec">
        <div class="hs-insp-title">항목 관리 (${(sl[field] || []).length}개)</div>
        <div class="hs-insp-grid2">
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('${field}','add')">+ 항목 추가</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('${field}','del')">- 마지막 삭제</button>
        </div>
      </div>`;
    } else if (sl.type === 'dual_chart') {
      const lc = sl.leftChart || { chartType: 'bar', labels: ['1Q', '2Q', '3Q'], values: [30, 55, 70] };
      const rc = sl.rightChart || { chartType: 'donut', labels: ['A', 'B', 'C'], values: [50, 30, 20] };
      contextual = `<div class="hs-insp-sec">
        <div class="hs-insp-title">좌측 그래프 설정</div>
        <button type="button" class="hs-btn primary" style="justify-content:center;" onclick="NewtHtmlSlides.openDataEditor('dualLeft')">📊 좌측 표로 편집</button>
        <div class="hs-seg">${[['bar', '막대'], ['hbar', '가로'], ['line', '선'], ['donut', '도넛']].map(([k, l]) => `<button type="button" class="${(lc.chartType || 'bar') === k ? 'active' : ''}" onclick="NewtHtmlSlides.updateDualChart('leftChart','chartType','${k}')">${l}</button>`).join('')}</div>
        <input class="hs-insp-input" value="${esc((lc.labels || []).join(', '))}" placeholder="항목 CSV" onchange="NewtHtmlSlides.updateDualChartCsv('leftChart','labels',this.value)"/>
        <input class="hs-insp-input" value="${esc((lc.values || []).join(', '))}" placeholder="값 CSV" onchange="NewtHtmlSlides.updateDualChartCsv('leftChart','values',this.value)"/>
        <div class="hs-insp-title" style="margin-top:6px;">우측 그래프 설정</div>
        <button type="button" class="hs-btn primary" style="justify-content:center;" onclick="NewtHtmlSlides.openDataEditor('dualRight')">📊 우측 표로 편집</button>
        <div class="hs-seg">${[['bar', '막대'], ['hbar', '가로'], ['line', '선'], ['donut', '도넛']].map(([k, l]) => `<button type="button" class="${(rc.chartType || 'donut') === k ? 'active' : ''}" onclick="NewtHtmlSlides.updateDualChart('rightChart','chartType','${k}')">${l}</button>`).join('')}</div>
        <input class="hs-insp-input" value="${esc((rc.labels || []).join(', '))}" placeholder="항목 CSV" onchange="NewtHtmlSlides.updateDualChartCsv('rightChart','labels',this.value)"/>
        <input class="hs-insp-input" value="${esc((rc.values || []).join(', '))}" placeholder="값 CSV" onchange="NewtHtmlSlides.updateDualChartCsv('rightChart','values',this.value)"/>
      </div>`;
    } else if (sl.type === 'image_split' || sl.type === 'hero_image') {
      contextual = `<div class="hs-insp-sec">
        <div class="hs-insp-title">이미지 설정</div>
        <div class="hs-seg">
          <button type="button" class="${sl.side === 'left' ? 'active' : ''}" onclick="NewtHtmlSlides.updateSlideField('side','left')">좌측</button>
          <button type="button" class="${sl.side !== 'left' ? 'active' : ''}" onclick="NewtHtmlSlides.updateSlideField('side','right')">우측</button>
        </div>
        <button type="button" class="hs-btn primary" style="justify-content:center;" onclick="document.getElementById('hsImgUploadInput')?.click()">이미지 업로드</button>
        <input class="hs-insp-input" placeholder="이미지 URL" value="${esc(sl.imageUrl && !sl.imageUrl.startsWith('data:') ? sl.imageUrl : '')}" onchange="NewtHtmlSlides.updateSlideField('imageUrl',this.value)"/>
      </div>`;
    }

    el.innerHTML = `
      <div class="hs-insp-sec">
        <div class="hs-insp-title">자유 개체 추가</div>
        <div class="hs-insp-grid2">
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.addFreeItem('text')">+ 텍스트 상자</button>
          <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.openShapeGallery('add')">+ 도형 (36종)</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.openIconGallery()">+ 아이콘 (48종)</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.addFreeItem('table')">+ 표 삽입</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.addFreeItem('kpiBadge')">+ KPI / 게이지</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.addFreeItem('chart',{chartType:'bar'})">+ 막대 그래프</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.startDrawShapeMode('polygon')">+ 자유 다각형</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.addFreeItem('pin')">+ 주석 핀(ⓘ)</button>
        </div>
        <span style="font-size:11px;color:#64748b;">그래프를 <b>더블클릭</b>하면 엑셀처럼 표로 수정·복붙할 수 있습니다.</span>
      </div>
      <div class="hs-insp-sec">
        <div class="hs-insp-title">프로 디자인 · 팔레트</div>
        <div class="hs-insp-grid2">
          <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.openPaletteStudio()">🎨 팔레트 스튜디오</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.autoPolishSlide()">✨ 자동 다듬기</button>
        </div>
      </div>
      <div class="hs-insp-sec">
        <div class="hs-insp-title">호버 주석 (툴팁) · ${collectDeckTooltips().length}개</div>
        <div class="hs-insp-grid2">
          <button type="button" class="hs-btn ${getTooltipConfig().enabled ? 'primary' : ''}" onclick="NewtHtmlSlides.toggleTooltipsEnabled()">${getTooltipConfig().enabled ? '툴팁 ON' : '툴팁 OFF'}</button>
          <button type="button" class="hs-btn" onclick="NewtHtmlSlides.openTooltipManager()">주석 목록 · 설정</button>
        </div>
      </div>
      <div class="hs-insp-sec">
        <div class="hs-insp-title">현재 슬라이드 유형</div>
        <div style="font-size:13.5px;font-weight:800;color:#0f172a;">${esc(def.name)}</div>
        <button type="button" class="hs-btn" style="justify-content:center;" onclick="NewtHtmlSlides.openLayoutPicker('convert')">레이아웃 유형 바꾸기 (30종)</button>
      </div>
      <div class="hs-insp-sec">
        <div class="hs-insp-title">배경 · 전환 효과</div>
        <div class="hs-seg">
          <button type="button" class="${sl.variant !== 'inverted' ? 'active' : ''}" onclick="NewtHtmlSlides.updateSlideField('variant','default')">기본</button>
          <button type="button" class="${sl.variant === 'inverted' ? 'active' : ''}" onclick="NewtHtmlSlides.updateSlideField('variant','inverted')">강조 다크</button>
        </div>
        <div class="hs-insp-row">
          <label class="hs-insp-lbl" style="margin:0;white-space:nowrap;">직접 배경색</label>
          <input type="color" class="hs-insp-color" style="flex:1;" value="${sl.customBg && sl.customBg.startsWith('#') ? sl.customBg : '#ffffff'}" onchange="NewtHtmlSlides.setSlideCustomBg(this.value)"/>
          <button type="button" class="hs-btn" style="height:28px;font-size:11px;" onclick="NewtHtmlSlides.setSlideCustomBg('')">기본</button>
        </div>
        <select class="hs-insp-select" onchange="NewtHtmlSlides.updateSlideField('transition',this.value)">
          <option value="fade" ${sl.transition === 'fade' ? 'selected' : ''}>전환: 페이드</option>
          <option value="slide" ${sl.transition === 'slide' ? 'selected' : ''}>전환: 밀어내기</option>
          <option value="zoom" ${sl.transition === 'zoom' ? 'selected' : ''}>전환: 확대</option>
          <option value="none" ${sl.transition === 'none' ? 'selected' : ''}>전환: 없음</option>
        </select>
      </div>
      ${contextual}
      <div class="hs-insp-sec">
        <div class="hs-insp-title">덱 공통 설정</div>
        <input class="hs-insp-input" value="${esc(state.deck?.footer || '')}" placeholder="바닥글 텍스트" onchange="NewtHtmlSlides.setDeckFooter(this.value)"/>
        <label style="display:flex;align-items:center;gap:6px;font-size:12px;color:#334155;cursor:pointer;">
          <input type="checkbox" ${state.deck?.showNumbers !== false ? 'checked' : ''} onchange="NewtHtmlSlides.setShowNumbers(this.checked)"/>
          슬라이드 번호 표시
        </label>
      </div>
    `;
  }

  function renderAll() {
    if (!state.initialized) return;
    const thSel = document.getElementById('hsThemeSelect');
    if (thSel && state.deck?.theme) thSel.value = state.deck.theme;
    renderRail();
    renderStage();
    renderInspector();
    renderStatusBar();
    syncRibbonValues();
    requestAnimationFrame(() => fitStageAndThumbs());
  }

  /* ==================== FREEFORM & UNIFIED STYLING API ==================== */
  function addFreeItem(type, opts = {}) {
    if (!state.initialized) init();
    const sl = currentSlide();
    if (!sl) return;
    if (type === 'image') { triggerFreeImageUpload(false); return; }
    if (!Array.isArray(sl.freeItems)) sl.freeItems = [];
    pushUndo();
    const theme = getActiveTheme();
    const offset = (sl.freeItems.length % 5) * 20;
    const base = {
      id: uid('fi'), type,
      x: Number.isFinite(opts.x) ? opts.x : 340 + offset,
      y: Number.isFinite(opts.y) ? opts.y : 200 + offset,
      rotate: Number.isFinite(opts.rotate) ? opts.rotate : 0,
      opacity: Number.isFinite(opts.opacity) ? opts.opacity : 1,
      fontFamily: opts.fontFamily || "'Pretendard','Malgun Gothic',sans-serif",
    };
    let item;
    if (type === 'text') {
      item = { ...base, w: 360, h: 78, text: opts.text ?? '여기에 텍스트를 입력하세요', fontSize: 26, color: sl.variant === 'inverted' ? theme.invText : theme.text, bg: 'transparent', bold: true, align: 'left', valign: 'middle' };
    } else if (type === 'rect') {
      item = { ...base, w: 280, h: 150, text: opts.text ?? '사각형 도형', fontSize: 20, color: '#ffffff', bg: theme.primary, bold: true, align: 'center', valign: 'middle', borderRadius: 4, borderWidth: 0, borderColor: theme.accent };
    } else if (type === 'roundRect') {
      item = { ...base, w: 300, h: 150, text: opts.text ?? '둥근 사각형', fontSize: 20, color: '#0f172a', bg: '#eef2ff', bold: true, align: 'center', valign: 'middle', borderRadius: 18, borderWidth: 2, borderColor: '#4f46e5' };
    } else if (type === 'circle') {
      item = { ...base, w: 170, h: 170, text: opts.text ?? '핵심', fontSize: 24, color: '#ffffff', bg: '#4f46e5', bold: true, align: 'center', valign: 'middle', borderWidth: 0, borderColor: '#312e81' };
    } else if (type === 'arrow') {
      item = { ...base, w: 230, h: 86, text: opts.text ?? '핵심 단계', fontSize: 17, color: '#ffffff', bg: '#2563eb', bold: true, align: 'center', borderWidth: 0, borderColor: '#1d4ed8' };
    } else if (type === 'line') {
      item = { ...base, w: 420, h: 20, borderWidth: 4, borderColor: theme.accent || '#4f46e5', color: theme.accent || '#4f46e5' };
    } else if (type === 'callout') {
      item = { ...base, w: 320, h: 130, text: opts.text ?? '강조 코멘트를 입력하세요', fontSize: 18, color: '#1e293b', bg: '#fef3c7', bold: false, align: 'left', valign: 'middle', borderRadius: 14, borderWidth: 2, borderColor: '#f59e0b' };
    } else if (type === 'pin') {
      item = {
        ...base, w: 38, h: 38, text: opts.text ?? 'i', fontSize: 19, color: '#ffffff',
        bg: theme.accent || '#2563eb', bold: true, align: 'center', valign: 'middle',
        borderWidth: 0, borderColor: '#ffffff',
        tooltip: opts.tooltip || {
          title: '보충 설명',
          body: '마우스를 올리면 상세 주석이 표시됩니다.\n도구 탭 또는 우측 패널에서 내용을 수정하세요.',
        },
      };
    } else if (type === 'chart') {
      item = {
        ...base,
        x: Number.isFinite(opts.x) ? opts.x : 320 + offset,
        y: Number.isFinite(opts.y) ? opts.y : 150 + offset,
        w: 540, h: 320,
        chartType: opts.chartType || 'bar',
        chartTitle: opts.chartTitle || '자유 그래프 (우측에서 데이터 수정)',
        labels: Array.isArray(opts.labels) ? opts.labels : ['1Q', '2Q', '3Q', '4Q'],
        values: Array.isArray(opts.values) ? opts.values : [38, 62, 54, 88],
        highlightIdx: Number.isFinite(opts.highlightIdx) ? opts.highlightIdx : -1,
        unit: opts.unit || '',
        bg: theme.surface || '#ffffff', borderColor: theme.border || '#cbd5e1', borderWidth: 1, borderRadius: 14,
      };
    } else if (type === 'table') {
      item = {
        ...base,
        x: Number.isFinite(opts.x) ? opts.x : 300 + offset,
        y: Number.isFinite(opts.y) ? opts.y : 200 + offset,
        w: 560, h: 240,
        headers: Array.isArray(opts.headers) ? opts.headers : ['구분', '기존(As-Is)', '개선(To-Be)'],
        rows: Array.isArray(opts.rows) ? opts.rows : [['소요 시간', '3.5시간', '45분'], ['오류율', '4.2%', '0.3%'], ['만족도', '74점', '96점']],
        highlightCol: Number.isFinite(opts.highlightCol) ? opts.highlightCol : 2,
        striped: true,
        headerBg: theme.primary || '#1e3a5f',
        bg: theme.surface || '#ffffff',
        color: theme.text || '#0f172a',
        borderColor: theme.border || '#cbd5e1',
        borderWidth: 1,
        borderRadius: 12,
        fontSize: 15,
      };
    } else if (type === 'icon') {
      item = {
        ...base,
        w: 84, h: 84,
        iconId: opts.iconId || 'rocket',
        bg: opts.bg || theme.accentSoft || '#eff6ff',
        color: opts.color || theme.accent || '#2563eb',
        borderRadius: 22,
        borderWidth: 0,
      };
    } else if (type === 'kpiBadge') {
      item = {
        ...base,
        w: 270, h: 104,
        widgetStyle: opts.widgetStyle || 'progress',
        label: opts.label || '목표 달성률',
        value: opts.value || '86%',
        delta: opts.delta || '▲ +14.2%',
        percent: Number.isFinite(opts.percent) ? opts.percent : 86,
        bg: theme.surface || '#ffffff',
        color: theme.text || '#0f172a',
        accentColor: theme.accent || '#2563eb',
        borderColor: theme.border || '#cbd5e1',
        borderWidth: 1,
        borderRadius: 14,
      };
    } else {
      return;
    }
    if (Number.isFinite(opts.w)) item.w = opts.w;
    if (Number.isFinite(opts.h)) item.h = opts.h;
    sl.freeItems.push(item);
    state.selectedTarget = { kind: 'free', id: item.id };
    saveState();
    renderAll();
    toast('개체가 추가되었습니다. 드래그하여 이동·크기를 조절하세요.');
  }

  function triggerFreeImageUpload(replaceCurrent = false) {
    state.replaceFreeImageId = replaceCurrent && state.selectedTarget?.kind === 'free' ? state.selectedTarget.id : null;
    document.getElementById('hsFreeImgInput')?.click();
  }

  function applyStyleProp(prop, val) {
    if (!state.selectedTarget) {
      toast('편집할 텍스트나 도형을 먼저 클릭하세요.');
      return;
    }
    pushUndo();
    if (state.selectedTarget.kind === 'free') {
      const it = getSelectedFree();
      if (!it) return;
      it[prop] = val;
      if (it.type === 'line' && (prop === 'color' || prop === 'bg')) it.borderColor = val;
    } else {
      const key = currentElStyleKey();
      const st = key ? ensureBindStyleObj(key) : null;
      if (!st) return;
      st[prop] = val;
    }
    saveState();
    renderAll();
  }

  function nudgeFontSize(delta) {
    if (!state.selectedTarget) { toast('텍스트나 도형을 먼저 클릭하세요.'); return; }
    let cur = 22;
    if (state.selectedTarget.kind === 'free') {
      cur = getSelectedFree()?.fontSize || 20;
    } else {
      const st = currentSlide()?.elStyles?.[state.selectedTarget.path];
      if (st?.fontSize) cur = st.fontSize;
      else {
        const node = document.querySelector(`#hsStageSizer [data-bind="${CSS.escape(state.selectedTarget.path)}"]`);
        if (node) cur = parseFloat(getComputedStyle(node).fontSize) || 24;
      }
    }
    applyStyleProp('fontSize', Math.max(10, Math.min(96, Math.round(cur + delta))));
  }

  function toggleStyleFlag(flag) {
    if (!state.selectedTarget) { toast('편집할 텍스트나 도형을 먼저 클릭하세요.'); return; }
    pushUndo();
    if (state.selectedTarget.kind === 'free') {
      const it = getSelectedFree();
      if (!it) return;
      it[flag] = !it[flag];
    } else {
      const key = currentElStyleKey();
      const st = key ? ensureBindStyleObj(key) : null;
      if (!st) return;
      st[flag] = !st[flag];
    }
    saveState();
    renderAll();
  }

  function updateFreeProp(prop, val) {
    const it = getSelectedFree();
    if (!it) return;
    pushUndo();
    it[prop] = val;
    saveState();
    renderAll();
  }

  function updateFreeChartCsv(field, csvStr) {
    const it = getSelectedFree();
    if (!it || it.type !== 'chart') return;
    pushUndo();
    const parts = String(csvStr || '').split(',').map((s) => s.trim()).filter(Boolean);
    it[field] = field === 'values' ? parts.map((v) => parseFloat(v) || 0) : parts;
    saveState();
    renderAll();
  }

  function reorderSelectedFree(dir) {
    const sl = currentSlide();
    if (!sl || state.selectedTarget?.kind !== 'free' || !Array.isArray(sl.freeItems)) return;
    const idx = sl.freeItems.findIndex((x) => x.id === state.selectedTarget.id);
    if (idx === -1) return;
    pushUndo();
    const [item] = sl.freeItems.splice(idx, 1);
    if (dir === 'front') sl.freeItems.push(item);
    else if (dir === 'back') sl.freeItems.unshift(item);
    else if (dir === 'forward') sl.freeItems.splice(Math.min(sl.freeItems.length, idx + 1), 0, item);
    else sl.freeItems.splice(Math.max(0, idx - 1), 0, item);
    saveState();
    renderAll();
  }

  function alignSelectedFree(edge) {
    const it = getSelectedFree();
    if (!it) { toast('정렬할 자유 개체를 먼저 클릭하세요.'); return; }
    pushUndo();
    if (edge === 'left') it.x = 60;
    else if (edge === 'center') it.x = Math.round((1280 - (it.w || 200)) / 2);
    else if (edge === 'right') it.x = Math.max(0, 1280 - (it.w || 200) - 60);
    else if (edge === 'top') it.y = 50;
    else if (edge === 'middle') it.y = Math.round((720 - (it.h || 80)) / 2);
    else if (edge === 'bottom') it.y = Math.max(0, 720 - (it.h || 80) - 50);
    saveState();
    renderAll();
  }

  function nudgeSelectedTarget(dx, dy) {
    if (!state.selectedTarget) return;
    pushUndo();
    if (state.selectedTarget.kind === 'free') {
      const it = getSelectedFree();
      if (!it) return;
      it.x = Math.round((it.x || 0) + dx);
      it.y = Math.round((it.y || 0) + dy);
    } else {
      const key = currentElStyleKey();
      const st = key ? ensureBindStyleObj(key) : null;
      if (!st) return;
      st.dx = Math.round((st.dx || 0) + dx);
      st.dy = Math.round((st.dy || 0) + dy);
    }
    saveState();
    renderAll();
  }

  function copySelectedFree() {
    const it = getSelectedFree();
    if (!it) return;
    state.clipboardFree = JSON.parse(JSON.stringify(it));
    toast('개체가 복사되었습니다.');
  }

  function cutSelectedFree() {
    copySelectedFree();
    deleteSelectedFree();
  }

  function pasteFreeItem() {
    if (!state.clipboardFree) return;
    const sl = currentSlide();
    if (!sl) return;
    if (!Array.isArray(sl.freeItems)) sl.freeItems = [];
    pushUndo();
    const clone = JSON.parse(JSON.stringify(state.clipboardFree));
    clone.id = uid('fi');
    clone.x = (clone.x || 100) + 26;
    clone.y = (clone.y || 100) + 26;
    sl.freeItems.push(clone);
    state.selectedTarget = { kind: 'free', id: clone.id };
    saveState();
    renderAll();
  }

  function duplicateSelectedFree() {
    if (state.selectedTarget?.kind !== 'free') { duplicateSlide(); return; }
    copySelectedFree();
    pasteFreeItem();
  }

  function deleteSelectedFree() {
    const sl = currentSlide();
    if (!sl || state.selectedTarget?.kind !== 'free' || !Array.isArray(sl.freeItems)) {
      toast('삭제할 자유 개체를 선택하세요.');
      return;
    }
    pushUndo();
    sl.freeItems = sl.freeItems.filter((x) => x.id !== state.selectedTarget.id);
    state.selectedTarget = null;
    state.pointEditMode = false;
    state.activeVertexIdx = -1;
    saveState();
    renderAll();
  }

  /* ==================== VECTOR SHAPE GALLERY, POINT EDIT & FREEFORM DRAW (v29) ==================== */
  function openShapeGallery(mode = 'add') {
    if (!state.initialized) init();
    hideFloatTooltip();
    ensureModals();
    state.shapeGalleryMode = mode === 'convert' ? 'convert' : 'add';
    const title = document.getElementById('hsShapeModalTitle');
    if (title) title.textContent = state.shapeGalleryMode === 'convert' ? '선택 도형 모양 바꾸기 (36종)' : '프리젠테이션 벡터 도형 선택 (36종)';
    renderShapeGallery();
    document.getElementById('hsShapeModal')?.classList.add('open');
  }

  function renderShapeGallery() {
    const catBar = document.getElementById('hsShapeCats');
    const grid = document.getElementById('hsShapeGrid');
    if (!catBar || !grid || !C().SHAPE_PRESETS) return;
    catBar.innerHTML = C().SHAPE_CATEGORIES.map((cat) =>
      `<button type="button" class="hs-cat-pill${state.shapeGalleryCat === cat ? ' active' : ''}" onclick="NewtHtmlSlides._setShapeCat('${esc(cat)}')">${esc(cat)}</button>`
    ).join('');
    const list = state.shapeGalleryCat === '전체'
      ? C().SHAPE_PRESETS
      : C().SHAPE_PRESETS.filter((s) => s.category === state.shapeGalleryCat);
    grid.innerHTML = list.map((s) => `
      <button type="button" class="hs-shape-card" onclick="NewtHtmlSlides._pickShape('${esc(s.id)}')" title="${esc(s.name)}">
        ${C().renderShapePreviewSvg(s)}
        <span>${esc(s.name)}</span>
      </button>`).join('');
  }

  function _setShapeCat(cat) { state.shapeGalleryCat = cat; renderShapeGallery(); }
  function _pickShape(shapeId) {
    closeModals();
    if (state.shapeGalleryMode === 'convert') convertSelectedToShape(shapeId);
    else addShapePreset(shapeId);
  }

  function addShapePreset(shapeId = 'chevron', opts = {}) {
    if (!state.initialized) init();
    const sl = currentSlide();
    if (!sl) return;
    if (!Array.isArray(sl.freeItems)) sl.freeItems = [];
    const preset = C().getShapePreset(shapeId);
    const theme = getActiveTheme();
    const offset = (sl.freeItems.length % 5) * 18;
    const isOpen = preset.closed === false;
    pushUndo();
    const item = {
      id: uid('sh'),
      type: 'shape',
      shapePreset: preset.id,
      x: Number.isFinite(opts.x) ? opts.x : 340 + offset,
      y: Number.isFinite(opts.y) ? opts.y : 200 + offset,
      w: Number.isFinite(opts.w) ? opts.w : (preset.defaultW || 240),
      h: Number.isFinite(opts.h) ? opts.h : (preset.defaultH || 120),
      rotate: 0,
      opacity: 1,
      points: preset.points.map((p) => ({ ...p })),
      closed: preset.closed !== false,
      smooth: Boolean(preset.smooth),
      arrowStart: Boolean(preset.arrowStart),
      arrowEnd: Boolean(preset.arrowEnd),
      strokeDash: '',
      bg: isOpen ? 'transparent' : (opts.bg || preset.defaultBg || theme.primary || '#2563eb'),
      borderColor: isOpen ? (opts.borderColor || preset.defaultBg || theme.accent || '#2563eb') : (opts.borderColor || '#1e3a5f'),
      borderWidth: isOpen ? (Number.isFinite(opts.borderWidth) ? opts.borderWidth : 4) : (Number.isFinite(opts.borderWidth) ? opts.borderWidth : 0),
      color: opts.color || preset.defaultColor || '#ffffff',
      text: opts.text !== undefined ? opts.text : (preset.defaultText ?? ''),
      fontFamily: "'Pretendard','Malgun Gothic',sans-serif",
      fontSize: Number.isFinite(opts.fontSize) ? opts.fontSize : 19,
      bold: true,
      align: 'center',
      valign: 'middle',
    };
    sl.freeItems.push(item);
    state.selectedTarget = { kind: 'free', id: item.id };
    state.pointEditMode = false;
    state.activeVertexIdx = -1;
    saveState();
    renderAll();
    toast(`'${preset.name}' 도형이 추가되었습니다. [✦ 점 편집]으로 자유롭게 변형할 수 있습니다.`);
  }

  function convertSelectedToShape(shapeId) {
    const it = getSelectedFree();
    if (!it) { addShapePreset(shapeId); return; }
    const preset = C().getShapePreset(shapeId);
    const theme = getActiveTheme();
    const isOpen = preset.closed === false;
    pushUndo();
    it.type = 'shape';
    it.shapePreset = preset.id;
    it.points = preset.points.map((p) => ({ ...p }));
    it.closed = preset.closed !== false;
    it.smooth = Boolean(preset.smooth);
    it.arrowStart = Boolean(preset.arrowStart);
    it.arrowEnd = Boolean(preset.arrowEnd);
    if (isOpen) {
      it.borderWidth = Math.max(3, Number(it.borderWidth) || 4);
      it.borderColor = it.borderColor || (it.bg && it.bg !== 'transparent' ? it.bg : theme.accent);
      it.bg = 'transparent';
    } else if (!it.bg || it.bg === 'transparent') {
      it.bg = preset.defaultBg || theme.primary;
    }
    state.activeVertexIdx = -1;
    saveState();
    renderAll();
    toast(`'${preset.name}' 모양으로 변경되었습니다.`);
  }

  function ensureSelectedEditableShape() {
    const it = getSelectedFree();
    if (!it) return null;
    if (it.type === 'shape' && Array.isArray(it.points) && it.points.length >= 2) return it;
    if (!['rect', 'roundRect', 'circle', 'arrow', 'callout', 'line'].includes(it.type)) return null;
    const conv = C().convertLegacyToShapePoints(it);
    it.type = 'shape';
    it.shapePreset = 'custom';
    it.points = conv.points;
    it.closed = conv.closed;
    it.smooth = conv.smooth;
    it.arrowStart = conv.arrowStart;
    it.arrowEnd = conv.arrowEnd;
    if (conv.closed === false) {
      it.borderWidth = Math.max(3, Number(it.borderWidth) || 4);
      it.borderColor = it.borderColor || it.color || '#2563eb';
      it.bg = 'transparent';
    }
    return it;
  }

  function togglePointEditMode() {
    if (state.pointEditMode) { exitPointEditMode(); return; }
    const it = ensureSelectedEditableShape();
    if (!it) {
      toast('편집할 도형을 먼저 클릭하거나 [도형(36종)]으로 추가하세요.');
      return;
    }
    state.pointEditMode = true;
    state.activeVertexIdx = 0;
    renderAll();
    toast('점 편집 모드: 꼭짓점 드래그·+점 추가·더블클릭 곡선화 (Esc 완료)');
  }

  function exitPointEditMode() {
    state.pointEditMode = false;
    state.activeVertexIdx = -1;
    renderAll();
  }

  function normalizeShapeBounds(it) {
    if (!it || !Array.isArray(it.points) || !it.points.length) return;
    const ow = Math.max(1, Number(it.w) || 200);
    const oh = Math.max(1, Number(it.h) || 100);
    const ox = Number(it.x) || 0;
    const oy = Number(it.y) || 0;
    const abs = it.points.map((p) => ({
      x: ox + ((Number(p.x) || 0) * ow) / 100,
      y: oy + ((Number(p.y) || 0) * oh) / 100,
      curve: Boolean(p.curve),
    }));
    const minX = Math.min(...abs.map((p) => p.x));
    const maxX = Math.max(...abs.map((p) => p.x));
    const minY = Math.min(...abs.map((p) => p.y));
    const maxY = Math.max(...abs.map((p) => p.y));
    const nw = Math.max(24, maxX - minX);
    const nh = Math.max(24, maxY - minY);
    it.x = Math.round(minX);
    it.y = Math.round(minY);
    it.w = Math.round(nw);
    it.h = Math.round(nh);
    it.points = abs.map((p) => ({
      x: +(((p.x - minX) / nw) * 100).toFixed(2),
      y: +(((p.y - minY) / nh) * 100).toFixed(2),
      ...(p.curve ? { curve: true } : {}),
    }));
  }

  function liveUpdateShapeSvgDom(itemEl, it) {
    const svg = itemEl.querySelector('.ns-free-shape-svg');
    if (!svg || !C().buildShapePathD) return;
    const w = Math.max(20, Math.round(it.w || 220));
    const h = Math.max(20, Math.round(it.h || 120));
    const isClosed = it.closed !== false;
    const isSmooth = Boolean(it.smooth);
    const sw = isClosed ? (Number(it.borderWidth) || 0) : Math.max(3, Number(it.borderWidth) || 4);
    const pad = Math.max(8, sw + (it.arrowStart || it.arrowEnd ? 14 : 4));
    const d = C().buildShapePathD(it.points, w, h, isClosed, isSmooth);
    svg.setAttribute('viewBox', `${-pad} ${-pad} ${w + pad * 2} ${h + pad * 2}`);
    const pathEl = svg.querySelector('path');
    if (pathEl) pathEl.setAttribute('d', d);
    svg.querySelectorAll('polygon').forEach((pg) => pg.remove());
    if (!isClosed && it.points.length >= 2) {
      const stroke = it.borderColor || it.bg || '#2563eb';
      const pxPts = it.points.map((p) => ({ x: ((Number(p.x) || 0) * w) / 100, y: ((Number(p.y) || 0) * h) / 100 }));
      const headSize = Math.max(12, Math.min(26, sw * 3.1));
      let heads = '';
      if (it.arrowEnd) heads += C().buildArrowHeadSvg(pxPts[pxPts.length - 2], pxPts[pxPts.length - 1], stroke, headSize);
      if (it.arrowStart) heads += C().buildArrowHeadSvg(pxPts[1], pxPts[0], stroke, headSize);
      if (heads) svg.insertAdjacentHTML('beforeend', heads);
    }
    const n = it.points.length;
    itemEl.querySelectorAll('.ns-pt-vertex').forEach((vEl) => {
      const vi = Number(vEl.dataset.ptIdx);
      const pt = it.points[vi];
      if (pt) { vEl.style.left = `${pt.x}%`; vEl.style.top = `${pt.y}%`; }
    });
    itemEl.querySelectorAll('.ns-pt-mid').forEach((mEl) => {
      const ei = Number(mEl.dataset.edgeIdx);
      const a = it.points[ei];
      const b = it.points[(ei + 1) % n];
      if (a && b) {
        mEl.style.left = `${((Number(a.x) + Number(b.x)) / 2).toFixed(2)}%`;
        mEl.style.top = `${((Number(a.y) + Number(b.y)) / 2).toFixed(2)}%`;
      }
    });
  }

  function startVertexDrag(e, it, vIdx, itemEl, skipPushUndo = false) {
    if (!Array.isArray(it.points) || !it.points[vIdx]) return;
    state.isPointerDragging = true;
    hideFloatTooltip();
    const scale = Math.max(0.15, state.currentScale || 1);
    const sx = e.clientX, sy = e.clientY;
    const w = Math.max(20, Number(it.w) || 200);
    const h = Math.max(20, Number(it.h) || 100);
    const ox = Number(it.points[vIdx].x) || 0;
    const oy = Number(it.points[vIdx].y) || 0;
    let moved = skipPushUndo;
    let pushed = skipPushUndo;
    const move = (me) => {
      if (!moved && Math.hypot(me.clientX - sx, me.clientY - sy) > 2) {
        if (!pushed) { pushUndo(); pushed = true; }
        moved = true;
      }
      if (!moved) return;
      const dxPct = ((me.clientX - sx) / scale / w) * 100;
      const dyPct = ((me.clientY - sy) / scale / h) * 100;
      it.points[vIdx].x = +Math.max(-200, Math.min(300, ox + dxPct)).toFixed(2);
      it.points[vIdx].y = +Math.max(-200, Math.min(300, oy + dyPct)).toFixed(2);
      liveUpdateShapeSvgDom(itemEl, it);
    };
    const up = () => {
      state.isPointerDragging = false;
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      if (moved) {
        normalizeShapeBounds(it);
        saveState();
        renderAll();
      }
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  function toggleShapeSmooth() {
    const it = ensureSelectedEditableShape();
    if (!it) return;
    pushUndo();
    it.smooth = !it.smooth;
    saveState();
    renderAll();
  }

  function toggleShapeClosed() {
    const it = ensureSelectedEditableShape();
    if (!it) return;
    const theme = getActiveTheme();
    pushUndo();
    it.closed = it.closed === false;
    if (it.closed === false) {
      it.borderWidth = Math.max(3, Number(it.borderWidth) || 4);
      it.borderColor = it.borderColor || (it.bg && it.bg !== 'transparent' ? it.bg : theme.accent);
      it.bg = 'transparent';
    } else if (!it.bg || it.bg === 'transparent') {
      it.bg = theme.primary || '#2563eb';
    }
    saveState();
    renderAll();
  }

  function toggleVertexCurve() {
    const it = getSelectedFree();
    if (!it || it.type !== 'shape' || state.activeVertexIdx < 0 || !it.points[state.activeVertexIdx]) return;
    pushUndo();
    it.points[state.activeVertexIdx].curve = !it.points[state.activeVertexIdx].curve;
    saveState();
    renderAll();
  }

  function deleteSelectedVertex() {
    const it = getSelectedFree();
    if (!it || it.type !== 'shape' || state.activeVertexIdx < 0) return;
    const minPts = it.closed === false ? 2 : 3;
    if (it.points.length <= minPts) {
      toast(`최소 ${minPts}개의 꼭짓점이 필요합니다.`);
      return;
    }
    pushUndo();
    it.points.splice(state.activeVertexIdx, 1);
    state.activeVertexIdx = Math.max(0, Math.min(it.points.length - 1, state.activeVertexIdx));
    normalizeShapeBounds(it);
    saveState();
    renderAll();
  }

  function flipSelectedShape(axis) {
    const it = ensureSelectedEditableShape();
    if (!it) return;
    pushUndo();
    it.points = it.points.map((p) => ({
      ...p,
      x: axis === 'h' ? +(100 - (Number(p.x) || 0)).toFixed(2) : p.x,
      y: axis === 'v' ? +(100 - (Number(p.y) || 0)).toFixed(2) : p.y,
    }));
    saveState();
    renderAll();
  }

  function setShapeDash(val) {
    const it = ensureSelectedEditableShape();
    if (!it) return;
    pushUndo();
    it.strokeDash = String(val || '');
    if (it.strokeDash && (!it.borderWidth || it.borderWidth <= 0)) it.borderWidth = 3;
    saveState();
    renderAll();
  }

  function toggleShapeArrow(end) {
    const it = getSelectedFree();
    if (!it || it.type !== 'shape') return;
    pushUndo();
    if (end === 'start') it.arrowStart = !it.arrowStart;
    else it.arrowEnd = !it.arrowEnd;
    saveState();
    renderAll();
  }

  /* ==================== DIRECT ON-CANVAS POLYGON & FREEHAND DRAWING ==================== */
  function simplifyPoints(pts, tol = 10) {
    if (pts.length <= 2) return pts;
    const first = pts[0], last = pts[pts.length - 1];
    const dx = last.x - first.x, dy = last.y - first.y;
    const lenSq = dx * dx + dy * dy;
    let maxDist = -1, idx = 0;
    for (let i = 1; i < pts.length - 1; i++) {
      let d;
      if (lenSq < 0.0001) {
        d = Math.hypot(pts[i].x - first.x, pts[i].y - first.y);
      } else {
        const t = Math.max(0, Math.min(1, ((pts[i].x - first.x) * dx + (pts[i].y - first.y) * dy) / lenSq));
        d = Math.hypot(pts[i].x - (first.x + t * dx), pts[i].y - (first.y + t * dy));
      }
      if (d > maxDist) { maxDist = d; idx = i; }
    }
    if (maxDist > tol) {
      const left = simplifyPoints(pts.slice(0, idx + 1), tol);
      const right = simplifyPoints(pts.slice(idx), tol);
      return left.slice(0, -1).concat(right);
    }
    return [first, last];
  }

  function createShapeFromSlidePoints(absPts, closed, smooth) {
    const sl = currentSlide();
    if (!sl || absPts.length < 2) return;
    if (!Array.isArray(sl.freeItems)) sl.freeItems = [];
    const theme = getActiveTheme();
    const minX = Math.min(...absPts.map((p) => p.x));
    const maxX = Math.max(...absPts.map((p) => p.x));
    const minY = Math.min(...absPts.map((p) => p.y));
    const maxY = Math.max(...absPts.map((p) => p.y));
    const w = Math.max(24, maxX - minX);
    const h = Math.max(24, maxY - minY);
    const normPts = absPts.map((p) => ({
      x: +(((p.x - minX) / w) * 100).toFixed(2),
      y: +(((p.y - minY) / h) * 100).toFixed(2),
    }));
    pushUndo();
    const item = {
      id: uid('sh'),
      type: 'shape',
      shapePreset: 'custom',
      x: Math.round(minX),
      y: Math.round(minY),
      w: Math.round(w),
      h: Math.round(h),
      rotate: 0,
      opacity: 1,
      points: normPts,
      closed: Boolean(closed),
      smooth: Boolean(smooth),
      arrowStart: false,
      arrowEnd: false,
      strokeDash: '',
      bg: closed ? (theme.accent || '#4f46e5') : 'transparent',
      borderColor: theme.primary || '#1e3a5f',
      borderWidth: closed ? 0 : 4,
      color: '#ffffff',
      text: '',
      fontFamily: "'Pretendard','Malgun Gothic',sans-serif",
      fontSize: 19,
      bold: true,
      align: 'center',
      valign: 'middle',
    };
    sl.freeItems.push(item);
    state.drawMode = null;
    state.drawPoints = [];
    state.selectedTarget = { kind: 'free', id: item.id };
    state.pointEditMode = false;
    state.activeVertexIdx = -1;
    saveState();
    renderAll();
    toast('자유 도형이 생성되었습니다. [✦ 점 편집]으로 미세 조정할 수 있습니다.');
  }

  function startDrawShapeMode(mode = 'polygon') {
    if (!state.initialized) init();
    hideFloatTooltip();
    state.pointEditMode = false;
    state.activeVertexIdx = -1;
    state.drawMode = mode === 'freehand' ? 'freehand' : 'polygon';
    state.drawPoints = [];
    renderAll();
    toast(state.drawMode === 'freehand' ? '마우스를 끌어 자유 곡선을 그려보세요.' : '슬라이드를 클릭해 꼭짓점을 찍고 [완료] 또는 더블클릭하세요.');
  }

  function finishDrawShapeMode() {
    if (state.drawMode === 'polygon') {
      if (state.drawPoints.length < 3) {
        toast('다각형을 만들려면 최소 3개 이상의 점을 찍어주세요.');
        return;
      }
      createShapeFromSlidePoints(state.drawPoints.slice(), true, false);
    } else if (state.drawMode === 'freehand') {
      cancelDrawShapeMode();
    }
  }

  function cancelDrawShapeMode() {
    state.drawMode = null;
    state.drawPoints = [];
    renderAll();
  }

  function mountDrawOverlay(slideEl) {
    slideEl.querySelector('.ns-draw-overlay')?.remove();
    slideEl.querySelector('.ns-draw-banner')?.remove();
    const banner = document.createElement('div');
    banner.className = 'ns-draw-banner';
    const isPoly = state.drawMode === 'polygon';
    banner.innerHTML = isPoly
      ? `<span>자유 다각형: 클릭으로 꼭짓점 추가 (시작점 클릭·더블클릭 완료)</span><button type="button" class="primary" onclick="NewtHtmlSlides.finishDrawShapeMode()">완료</button><button type="button" onclick="NewtHtmlSlides.cancelDrawShapeMode()">취소</button>`
      : `<span>자유 곡선: 캔버스 위를 드래그하면 매끄러운 도형으로 변환됩니다</span><button type="button" onclick="NewtHtmlSlides.cancelDrawShapeMode()">취소</button>`;
    slideEl.appendChild(banner);

    const ov = document.createElement('div');
    ov.className = 'ns-draw-overlay';
    ov.innerHTML = `<svg viewBox="0 0 1280 720" aria-hidden="true"></svg>`;
    const svg = ov.querySelector('svg');
    const toSlidePt = (ev) => {
      const rect = ov.getBoundingClientRect();
      return {
        x: Math.max(0, Math.min(1280, ((ev.clientX - rect.left) / Math.max(1, rect.width)) * 1280)),
        y: Math.max(0, Math.min(720, ((ev.clientY - rect.top) / Math.max(1, rect.height)) * 720)),
      };
    };
    const renderPreview = (cursorPt = null) => {
      const pts = state.drawPoints;
      if (!pts.length) { svg.innerHTML = ''; return; }
      const d = pts.map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ')
        + (isPoly && cursorPt ? ` L ${cursorPt.x.toFixed(1)} ${cursorPt.y.toFixed(1)}` : '');
      const dots = isPoly ? pts.map((p, i) => `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="${i === 0 ? 8 : 5}" fill="${i === 0 ? '#4f46e5' : '#fff'}" stroke="#4f46e5" stroke-width="2.5"/>`).join('') : '';
      svg.innerHTML = `<path d="${d}" fill="${isPoly && pts.length >= 3 ? 'rgba(79,70,229,0.14)' : 'none'}" stroke="#4f46e5" stroke-width="3" stroke-linejoin="round" stroke-linecap="round"/>${dots}`;
    };

    if (isPoly) {
      ov.addEventListener('mousedown', (e) => {
        if (e.button !== 0) return;
        e.stopPropagation();
        const pt = toSlidePt(e);
        if (state.drawPoints.length >= 3) {
          const p0 = state.drawPoints[0];
          if (Math.hypot(pt.x - p0.x, pt.y - p0.y) < 18) {
            finishDrawShapeMode();
            return;
          }
        }
        state.drawPoints.push(pt);
        renderPreview(pt);
      });
      ov.addEventListener('mousemove', (e) => renderPreview(toSlidePt(e)));
      ov.addEventListener('dblclick', (e) => {
        e.stopPropagation();
        if (state.drawPoints.length >= 3) finishDrawShapeMode();
      });
    } else {
      let drawing = false;
      ov.addEventListener('mousedown', (e) => {
        e.stopPropagation();
        drawing = true;
        state.drawPoints = [toSlidePt(e)];
        renderPreview();
      });
      ov.addEventListener('mousemove', (e) => {
        if (!drawing) return;
        const pt = toSlidePt(e);
        const last = state.drawPoints[state.drawPoints.length - 1];
        if (!last || Math.hypot(pt.x - last.x, pt.y - last.y) >= 6) {
          state.drawPoints.push(pt);
          renderPreview();
        }
      });
      const finishStroke = () => {
        if (!drawing) return;
        drawing = false;
        const raw = state.drawPoints.slice();
        if (raw.length < 3) { state.drawPoints = []; renderPreview(); return; }
        const closed = Math.hypot(raw[0].x - raw[raw.length - 1].x, raw[0].y - raw[raw.length - 1].y) < 48;
        const simp = simplifyPoints(closed ? raw.slice(0, -1) : raw, 10);
        if (simp.length < (closed ? 3 : 2)) { state.drawPoints = []; renderPreview(); return; }
        createShapeFromSlidePoints(simp, closed, true);
      };
      ov.addEventListener('mouseup', finishStroke);
      ov.addEventListener('mouseleave', finishStroke);
    }
    slideEl.appendChild(ov);
  }

  function resetSelectedBindStyle() {
    const sl = currentSlide();
    const key = currentElStyleKey();
    if (!sl || !key || !sl.elStyles) return;
    pushUndo();
    const keepTip = sl.elStyles[key]?.tooltip;
    delete sl.elStyles[key];
    if (keepTip) sl.elStyles[key] = { tooltip: keepTip };
    saveState();
    renderAll();
    toast('선택 요소의 위치와 서식이 초기화되었습니다. (호버 주석은 유지됩니다)');
  }

  function hideSelectedBox() {
    if (state.selectedTarget?.kind !== 'box') return;
    const key = currentElStyleKey();
    if (!key) return;
    pushUndo();
    ensureBindStyleObj(key).hidden = true;
    state.selectedTarget = null;
    saveState();
    renderAll();
    toast('선택한 요소를 숨겼습니다. (Ctrl+Z로 복원할 수 있습니다)');
  }

  /* ==================== HOVER TOOLTIP API & MODALS ==================== */
  function updateTooltipConfig(patch) {
    if (!state.initialized) init();
    hideFloatTooltip();
    pushUndo();
    state.deck.tooltipConfig = Object.assign({}, getTooltipConfig(), patch || {});
    saveState();
    renderAll();
    const pBtn = document.getElementById('hsPresTipBtn');
    if (pBtn) pBtn.textContent = state.deck.tooltipConfig.enabled ? '주석 ON(T)' : '주석 OFF(T)';
    if (!state.deck.tooltipConfig.enabled) hideFloatTooltip();
  }

  function toggleTooltipsEnabled() {
    const next = !getTooltipConfig().enabled;
    updateTooltipConfig({ enabled: next });
    toast(next ? '호버 주석 툴팁이 켜졌습니다.' : '호버 주석 툴팁이 꺼졌습니다.');
  }

  function toggleTooltipBadge() {
    const next = !getTooltipConfig().showBadge;
    updateTooltipConfig({ showBadge: next });
    toast(next ? '주석 표시 배지가 켜졌습니다.' : '주석 표시 배지가 숨겨졌습니다.');
  }

  function getSelectedTooltip() {
    if (!state.selectedTarget) return null;
    if (state.selectedTarget.kind === 'free') return normalizeTipObj(getSelectedFree()?.tooltip);
    const key = currentElStyleKey();
    return key ? normalizeTipObj(currentSlide()?.elStyles?.[key]?.tooltip) : null;
  }

  function setSelectedTooltip(title, body) {
    if (!state.selectedTarget) {
      toast('주석을 달 텍스트나 도형을 먼저 클릭하세요.');
      return;
    }
    const cleanTitle = String(title || '').trim();
    const cleanBody = String(body || '').trim();
    pushUndo();
    if (state.selectedTarget.kind === 'free') {
      const it = getSelectedFree();
      if (!it) return;
      if (!cleanTitle && !cleanBody) delete it.tooltip;
      else it.tooltip = { title: cleanTitle, body: cleanBody };
    } else {
      const key = currentElStyleKey();
      const st = key ? ensureBindStyleObj(key) : null;
      if (!st) return;
      if (!cleanTitle && !cleanBody) delete st.tooltip;
      else st.tooltip = { title: cleanTitle, body: cleanBody };
    }
    saveState();
    renderAll();
  }

  function clearSelectedTooltip() {
    if (!state.selectedTarget) { toast('주석을 삭제할 요소를 먼저 클릭하세요.'); return; }
    setSelectedTooltip('', '');
    toast('선택한 요소의 호버 주석을 삭제했습니다.');
  }

  function populateTooltipModal(focusEditor) {
    hideFloatTooltip();
    ensureModals();
    const tcfg = getTooltipConfig();
    const hasSel = Boolean(state.selectedTarget);
    const fields = document.getElementById('hsTipEditorFields');
    const hint = document.getElementById('hsTipNoTargetHint');
    const lbl = document.getElementById('hsTipTargetLabel');
    const clr = document.getElementById('hsTipClearBtn');
    if (fields) fields.style.display = hasSel ? 'flex' : 'none';
    if (hint) hint.style.display = hasSel ? 'none' : 'block';
    if (clr) clr.style.display = hasSel ? '' : 'none';
    if (lbl) {
      lbl.textContent = hasSel
        ? (state.selectedTarget.kind === 'free' ? '선택한 자유 개체의 호버 주석' : `선택한 텍스트 요소(${state.selectedTarget.path}) 주석`)
        : '호버 주석 편집 (선택된 요소 없음)';
    }
    if (hasSel) {
      const cur = getSelectedTooltip() || { title: '', body: '' };
      const ti = document.getElementById('hsTipTitleInput');
      const bi = document.getElementById('hsTipBodyInput');
      if (ti) ti.value = cur.title;
      if (bi) bi.value = cur.body;
    }
    const en = document.getElementById('hsTipCfgEnabled');
    const ed = document.getElementById('hsTipCfgEditor');
    const bg = document.getElementById('hsTipCfgBadge');
    const sy = document.getElementById('hsTipCfgStyle');
    const ps = document.getElementById('hsTipCfgPos');
    const mw = document.getElementById('hsTipCfgMaxW');
    const mwv = document.getElementById('hsTipCfgMaxWVal');
    if (en) en.checked = Boolean(tcfg.enabled);
    if (ed) ed.checked = Boolean(tcfg.editorPreview);
    if (bg) bg.checked = Boolean(tcfg.showBadge);
    if (sy) sy.value = tcfg.style || 'dark';
    if (ps) ps.value = tcfg.position || 'auto';
    if (mw) mw.value = String(tcfg.maxWidth || 320);
    if (mwv) mwv.textContent = String(tcfg.maxWidth || 320);
    document.getElementById('hsTooltipModal')?.classList.add('open');
    if (focusEditor && hasSel) {
      setTimeout(() => document.getElementById('hsTipBodyInput')?.focus(), 60);
    }
  }

  function openTooltipEditor() {
    if (!state.initialized) init();
    populateTooltipModal(true);
  }

  function openTooltipSettings() {
    if (!state.initialized) init();
    populateTooltipModal(false);
  }

  function saveTooltipModal() {
    const tcfgPatch = {
      enabled: Boolean(document.getElementById('hsTipCfgEnabled')?.checked),
      editorPreview: Boolean(document.getElementById('hsTipCfgEditor')?.checked),
      showBadge: Boolean(document.getElementById('hsTipCfgBadge')?.checked),
      style: document.getElementById('hsTipCfgStyle')?.value || 'dark',
      position: document.getElementById('hsTipCfgPos')?.value || 'auto',
      maxWidth: Number(document.getElementById('hsTipCfgMaxW')?.value) || 320,
    };
    pushUndo();
    state.deck.tooltipConfig = Object.assign({}, getTooltipConfig(), tcfgPatch);
    if (state.selectedTarget) {
      const title = String(document.getElementById('hsTipTitleInput')?.value || '').trim();
      const body = String(document.getElementById('hsTipBodyInput')?.value || '').trim();
      if (state.selectedTarget.kind === 'free') {
        const it = getSelectedFree();
        if (it) {
          if (!title && !body) delete it.tooltip;
          else it.tooltip = { title, body };
        }
      } else {
        const key = currentElStyleKey();
        const st = key ? ensureBindStyleObj(key) : null;
        if (st) {
          if (!title && !body) delete st.tooltip;
          else st.tooltip = { title, body };
        }
      }
    }
    saveState();
    closeModals();
    renderAll();
    toast('호버 주석 및 툴팁 설정이 저장되었습니다.');
  }

  function openTooltipManager() {
    if (!state.initialized) init();
    hideFloatTooltip();
    ensureModals();
    const list = collectDeckTooltips();
    const titleEl = document.getElementById('hsTipListTitle');
    const bodyEl = document.getElementById('hsTipListBody');
    if (titleEl) titleEl.textContent = `호버 주석(툴팁) 전체 목록 (${list.length}개)`;
    if (bodyEl) {
      if (!list.length) {
        bodyEl.innerHTML = `<div style="padding:26px 12px;text-align:center;font-size:13px;color:#64748b;line-height:1.6;">아직 등록된 호버 주석이 없습니다.<br/>상단 <b>주석 핀(ⓘ)</b> 버튼을 누르거나 슬라이드 요소를 클릭해 주석을 추가해 보세요.</div>`;
      } else {
        bodyEl.innerHTML = list.map((row) => `
          <div class="hs-tip-list-item">
            <div class="hs-tip-list-meta">
              <div>
                <span class="hs-tip-badge-pill">슬라이드 ${row.slideIdx + 1}</span>
                <span class="hs-tip-badge-pill" style="background:#f1f5f9;color:#334155;">${row.kind === 'free' ? esc(row.itemType === 'pin' ? '주석 핀(ⓘ)' : '자유 개체') : esc(row.key)}</span>
              </div>
              <div class="hs-tip-preview-title">${esc(row.tip.title || '(제목 없음)')}</div>
              <div class="hs-tip-preview-body">${esc(row.tip.body)}</div>
            </div>
            <div style="display:flex;gap:5px;flex-shrink:0;">
              <button type="button" class="hs-btn" style="height:28px;font-size:11.5px;" data-tip-act="jump" data-sidx="${row.slideIdx}" data-kind="${row.kind}" data-key="${esc(row.key)}">이동 · 편집</button>
              <button type="button" class="hs-btn" style="height:28px;font-size:11.5px;color:#b91c1c;" data-tip-act="del" data-sidx="${row.slideIdx}" data-kind="${row.kind}" data-key="${esc(row.key)}">삭제</button>
            </div>
          </div>`).join('');
      }
    }
    document.getElementById('hsTooltipListModal')?.classList.add('open');
  }

  function jumpToTooltip(slideIdx, kind, key) {
    if (slideIdx < 0 || slideIdx >= (state.deck?.slides || []).length) return;
    closeModals();
    state.currentIdx = slideIdx;
    state.selectedTarget = kind === 'free' ? { kind: 'free', id: key } : { kind: 'bind', path: key };
    renderAll();
    openTooltipEditor();
  }

  function deleteTooltipAt(slideIdx, kind, key) {
    const sl = state.deck?.slides?.[slideIdx];
    if (!sl) return;
    pushUndo();
    if (kind === 'free' && Array.isArray(sl.freeItems)) {
      const it = sl.freeItems.find((x) => x.id === key);
      if (it) delete it.tooltip;
    } else if (kind === 'bind' && sl.elStyles?.[key]) {
      delete sl.elStyles[key].tooltip;
    }
    saveState();
    renderAll();
    openTooltipManager();
    toast('주석이 삭제되었습니다.');
  }

  function setSlideCustomBg(val) {
    const sl = currentSlide();
    if (!sl) return;
    pushUndo();
    if (val) sl.customBg = val;
    else delete sl.customBg;
    saveState();
    renderAll();
  }

  function clearSelection() {
    state.selectedTarget = null;
    state.pointEditMode = false;
    state.activeVertexIdx = -1;
    renderAll();
  }

  /* ==================== SLIDE & DECK ACTIONS ==================== */
  function openLayoutPicker(mode = 'add') {
    if (!state.initialized) init();
    hideFloatTooltip();
    ensureModals();
    state.pickerMode = mode;
    const title = document.getElementById('hsPickerTitle');
    if (title) title.textContent = mode === 'convert' ? '현재 슬라이드 레이아웃 변경 (30종)' : '새 슬라이드 레이아웃 선택 (30종)';
    renderPickerModal();
    document.getElementById('hsPickerModal')?.classList.add('open');
  }

  function renderPickerModal() {
    const catBar = document.getElementById('hsPickerCats');
    const grid = document.getElementById('hsPickerGrid');
    if (!catBar || !grid) return;
    catBar.innerHTML = C().CATEGORIES.map((cat) =>
      `<button type="button" class="hs-cat-pill${state.pickerCat === cat ? ' active' : ''}" onclick="NewtHtmlSlides._setPickerCat('${esc(cat)}')">${esc(cat)}</button>`
    ).join('');
    const list = state.pickerCat === '전체' ? C().SLIDE_TYPES : C().SLIDE_TYPES.filter((t) => t.category === state.pickerCat);
    grid.innerHTML = list.map((t) => `
      <button type="button" class="hs-picker-card" onclick="NewtHtmlSlides._pickLayout('${t.id}')">
        ${t.wireframeSvg}
        <strong>${esc(t.name)}</strong>
        <span>${esc(t.desc)}</span>
      </button>`).join('');
  }

  function _setPickerCat(cat) { state.pickerCat = cat; renderPickerModal(); }
  function _pickLayout(typeId) { closeModals(); if (state.pickerMode === 'convert') convertSlideType(typeId); else addSlide(typeId); }

  function addSlide(typeId = 'three_col') {
    if (!state.initialized) init();
    pushUndo();
    const s = C().createSlide(typeId);
    state.deck.slides.splice(state.currentIdx + 1, 0, s);
    state.currentIdx++;
    state.selectedTarget = null;
    saveState();
    renderAll();
    requestAnimationFrame(() => {
      document.querySelector('#hsRailList .hs-thumb-row.active')?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    });
    toast(`'${C().getTypeDef(typeId).name}' 슬라이드가 추가되었습니다.`);
  }

  function convertSlideType(typeId) {
    const old = currentSlide();
    if (!old) return;
    pushUndo();
    const next = C().createSlide(typeId);
    next.id = old.id;
    if (old.title) next.title = old.title;
    if (old.subtitle) next.subtitle = old.subtitle;
    if (old.kicker) next.kicker = old.kicker;
    if (old.notes) next.notes = old.notes;
    if (old.customBg) next.customBg = old.customBg;
    if (Array.isArray(old.freeItems)) next.freeItems = old.freeItems;
    next.transition = old.transition || next.transition;
    state.deck.slides[state.currentIdx] = next;
    state.selectedTarget = null;
    saveState();
    renderAll();
    toast(`'${C().getTypeDef(typeId).name}' 레이아웃으로 변경되었습니다.`);
  }

  function moveSlide(delta) {
    const t = state.currentIdx + delta;
    if (t < 0 || t >= state.deck.slides.length) return;
    pushUndo();
    const [s] = state.deck.slides.splice(state.currentIdx, 1);
    state.deck.slides.splice(t, 0, s);
    state.currentIdx = t;
    saveState();
    renderAll();
  }

  function duplicateSlide() {
    const sl = currentSlide();
    if (!sl) return;
    pushUndo();
    const clone = JSON.parse(JSON.stringify(sl));
    clone.id = uid('sl');
    state.deck.slides.splice(state.currentIdx + 1, 0, clone);
    state.currentIdx++;
    state.selectedTarget = null;
    saveState();
    renderAll();
  }

  function deleteSlide() {
    if (state.deck.slides.length <= 1) { toast('최소 1장의 슬라이드는 남아있어야 합니다.'); return; }
    pushUndo();
    state.deck.slides.splice(state.currentIdx, 1);
    state.currentIdx = Math.max(0, state.currentIdx - 1);
    state.selectedTarget = null;
    saveState();
    renderAll();
  }

  function setTheme(themeId) {
    if (!C().THEMES[themeId]) return;
    pushUndo();
    state.deck.theme = themeId;
    saveState();
    renderAll();
    toast(`테마: ${C().THEMES[themeId].name}`);
  }

  /* ==================== PRO PALETTE STUDIO, DESIGN SYSTEM, DATA EDITOR & ICONS (v30) ==================== */
  function openPaletteStudio() {
    if (!state.initialized) init();
    hideFloatTooltip();
    ensureModals();
    const cur = getActiveTheme();
    const ds = getDesignSystem();
    const hexEl = document.getElementById('hsPalBaseHex');
    const modeEl = document.getElementById('hsPalMode');
    const harmEl = document.getElementById('hsPalHarmony');
    if (hexEl) hexEl.value = cur.baseHex || cur.primary || '#1e3a5f';
    if (modeEl) modeEl.value = cur.isDark ? 'dark' : 'light';
    if (harmEl) harmEl.value = cur.harmony || 'analogous';
    const sf = document.getElementById('hsPalSurface');
    const ty = document.getElementById('hsPalTypo');
    const mb = document.getElementById('hsPalMeshBtn');
    if (sf) sf.value = ds.surface || 'clean';
    if (ty) ty.value = ds.typo || 'modern';
    if (mb) { mb.classList.toggle('primary', Boolean(ds.meshBg)); mb.textContent = ds.meshBg ? '메쉬 배경 ON' : '메쉬 배경 OFF'; }
    previewCustomPalette();
    const grid = document.getElementById('hsPalPresetGrid');
    if (grid) {
      grid.innerHTML = Object.values(C().THEMES).map((t) => `
        <button type="button" class="hs-pal-card${state.deck?.theme === t.id ? ' active' : ''}" onclick="NewtHtmlSlides.setTheme('${t.id}'); NewtHtmlSlides.openPaletteStudio();">
          <div class="hs-pal-mini-swatches">
            <i style="background:${t.bg};border:1px solid ${t.border};"></i>
            <i style="background:${t.primary};"></i>
            <i style="background:${t.accent};"></i>
            <i style="background:${t.chartPalette?.[2] || t.muted};"></i>
          </div>
          <span>${esc(t.name)}</span>
        </button>`).join('');
    }
    document.getElementById('hsPaletteModal')?.classList.add('open');
  }

  function previewCustomPalette() {
    const bar = document.getElementById('hsPalPreviewBar');
    if (!bar || !C().generateHarmonicTheme) return;
    const baseHex = document.getElementById('hsPalBaseHex')?.value || '#1e3a5f';
    const mode = document.getElementById('hsPalMode')?.value || 'light';
    const harmony = document.getElementById('hsPalHarmony')?.value || 'analogous';
    const gen = C().generateHarmonicTheme(baseHex, mode, harmony);
    const cols = [gen.bg, gen.primary, gen.accent, gen.chartPalette[2], gen.chartPalette[3], gen.text];
    bar.innerHTML = cols.map((c) => `<i style="background:${c};" title="${c}"></i>`).join('');
  }

  function applyCustomPalette(baseHexArg, modeArg, harmonyArg, unifyAll = false) {
    if (!state.initialized) init();
    const baseHex = baseHexArg || document.getElementById('hsPalBaseHex')?.value || '#1e3a5f';
    const mode = modeArg || document.getElementById('hsPalMode')?.value || 'light';
    const harmony = harmonyArg || document.getElementById('hsPalHarmony')?.value || 'analogous';
    pushUndo();
    state.deck.customTheme = C().generateHarmonicTheme(baseHex, mode, harmony);
    state.deck.theme = 'custom';
    if (unifyAll) unifyDeckColors(true);
    saveState();
    renderAll();
    if (document.getElementById('hsPaletteModal')?.classList.contains('open')) openPaletteStudio();
    toast(unifyAll ? '맞춤 팔레트 생성 및 전체 슬라이드 색감 통일 완료!' : '맞춤 조화 팔레트가 적용되었습니다.');
  }

  function setDesignSystem(patch) {
    if (!state.initialized) init();
    pushUndo();
    state.deck.designSystem = Object.assign({}, getDesignSystem(), patch || {});
    saveState();
    renderAll();
    const mb = document.getElementById('hsPalMeshBtn');
    if (mb) {
      mb.classList.toggle('primary', Boolean(state.deck.designSystem.meshBg));
      mb.textContent = state.deck.designSystem.meshBg ? '메쉬 배경 ON' : '메쉬 배경 OFF';
    }
  }

  function toggleMeshBg() {
    const next = !getDesignSystem().meshBg;
    setDesignSystem({ meshBg: next });
    toast(next ? '은은한 메쉬 그라데이션 배경이 켜졌습니다.' : '메쉬 배경이 꺼졌습니다.');
  }

  function unifySingleSlideColors(sl, theme) {
    if (!sl) return 0;
    let count = 0;
    if (sl.elStyles && typeof sl.elStyles === 'object') {
      Object.values(sl.elStyles).forEach((st) => {
        if (st.color) { st.color = sl.variant === 'inverted' ? theme.invText : theme.text; count++; }
        if (st.bg && st.bg !== 'transparent') { st.bg = theme.accentSoft; count++; }
      });
    }
    if (Array.isArray(sl.freeItems)) {
      sl.freeItems.forEach((it, idx) => {
        const pal = theme.chartPalette || [theme.primary, theme.accent];
        if (it.type === 'shape' || ['rect', 'roundRect', 'circle', 'arrow', 'callout'].includes(it.type)) {
          if (it.closed === false) {
            it.borderColor = theme.accent;
          } else {
            const bgCol = idx % 2 === 0 ? theme.primary : theme.accent;
            it.bg = bgCol;
            it.borderColor = theme.primary;
            it.color = C().contrastTextForBg ? C().contrastTextForBg(bgCol) : '#ffffff';
          }
          count++;
        } else if (it.type === 'line') {
          it.borderColor = theme.accent;
          it.color = theme.accent;
          count++;
        } else if (it.type === 'pin') {
          it.bg = theme.accent;
          it.color = C().contrastTextForBg ? C().contrastTextForBg(theme.accent) : '#ffffff';
          count++;
        } else if (it.type === 'icon') {
          it.bg = theme.accentSoft;
          it.color = theme.accent;
          count++;
        } else if (it.type === 'table') {
          it.headerBg = theme.primary;
          it.bg = theme.surface;
          it.color = theme.text;
          it.borderColor = theme.border;
          count++;
        } else if (it.type === 'chart') {
          it.bg = theme.surface;
          it.borderColor = theme.border;
          it.color = theme.text;
          count++;
        } else if (it.type === 'kpiBadge') {
          it.bg = theme.surface;
          it.color = theme.text;
          it.accentColor = theme.accent || pal[1];
          it.borderColor = theme.border;
          count++;
        } else if (it.type === 'text') {
          it.color = sl.variant === 'inverted' ? theme.invText : theme.text;
          if (it.bg && it.bg !== 'transparent') it.bg = theme.accentSoft;
          count++;
        }
      });
    }
    return count;
  }

  function unifyDeckColors(silent = false) {
    if (!state.initialized) init();
    const theme = getActiveTheme();
    if (!silent) pushUndo();
    let changed = 0;
    (state.deck?.slides || []).forEach((sl) => {
      if (sl.customBg) { delete sl.customBg; changed++; }
      changed += unifySingleSlideColors(sl, theme);
    });
    if (!silent) {
      saveState();
      renderAll();
      toast(`전체 슬라이드 색감을 '${theme.name}' 팔레트로 통일했습니다. (${changed}개 요소)`);
    }
  }

  function autoPolishSlide() {
    if (!state.initialized) init();
    const sl = currentSlide();
    if (!sl) return;
    const theme = getActiveTheme();
    pushUndo();
    const fixed = unifySingleSlideColors(sl, theme);
    const items = Array.isArray(sl.freeItems) ? sl.freeItems : [];
    // Snap positions/sizes to clean 8px grid
    items.forEach((it) => {
      it.x = Math.round((Number(it.x) || 0) / 8) * 8;
      it.y = Math.round((Number(it.y) || 0) / 8) * 8;
      it.w = Math.max(24, Math.round((Number(it.w) || 80) / 8) * 8);
      it.h = Math.max(24, Math.round((Number(it.h) || 40) / 8) * 8);
    });
    // Align nearly-aligned Y tops (<= 14px)
    for (let i = 0; i < items.length; i++) {
      for (let j = i + 1; j < items.length; j++) {
        if (Math.abs(items[i].y - items[j].y) > 0 && Math.abs(items[i].y - items[j].y) <= 14) {
          items[j].y = items[i].y;
        }
        if (Math.abs(items[i].x - items[j].x) > 0 && Math.abs(items[i].x - items[j].x) <= 14) {
          items[j].x = items[i].x;
        }
      }
    }
    const ds = getDesignSystem();
    if (ds.surface === 'clean') {
      state.deck.designSystem = Object.assign({}, ds, { surface: 'elevated' });
    }
    saveState();
    renderAll();
    toast(`자동 다듬기 완료: 팔레트 ${fixed}건 통일 · 8px 그리드 정렬 · 입체 질감 적용`);
  }

  function tidyCurrentSlideItems(mode) {
    const sl = currentSlide();
    const items = Array.isArray(sl?.freeItems) ? sl.freeItems : [];
    if (!items.length) { toast('정렬할 자유 개체가 없습니다.'); return; }
    pushUndo();
    if (mode === 'snapGrid') {
      items.forEach((it) => {
        it.x = Math.round((Number(it.x) || 0) / 8) * 8;
        it.y = Math.round((Number(it.y) || 0) / 8) * 8;
        it.w = Math.max(24, Math.round((Number(it.w) || 80) / 8) * 8);
        it.h = Math.max(24, Math.round((Number(it.h) || 40) / 8) * 8);
      });
    } else if (mode === 'alignRow' && items.length >= 2) {
      const sorted = items.slice().sort((a, b) => a.x - b.x);
      const targetY = Math.round(sorted.reduce((acc, x) => acc + x.y, 0) / sorted.length);
      const totalW = sorted.reduce((acc, x) => acc + (x.w || 120), 0);
      const avail = 1140;
      const gap = Math.max(16, Math.round((avail - totalW) / Math.max(1, sorted.length - 1)));
      let cx = 70;
      sorted.forEach((it) => { it.x = cx; it.y = targetY; cx += (it.w || 120) + gap; });
    } else if (mode === 'alignCol' && items.length >= 2) {
      const sorted = items.slice().sort((a, b) => a.y - b.y);
      const targetX = Math.round(sorted.reduce((acc, x) => acc + x.x, 0) / sorted.length);
      const totalH = sorted.reduce((acc, x) => acc + (x.h || 80), 0);
      const avail = 560;
      const gap = Math.max(14, Math.round((avail - totalH) / Math.max(1, sorted.length - 1)));
      let cy = 80;
      sorted.forEach((it) => { it.x = targetX; it.y = cy; cy += (it.h || 80) + gap; });
    }
    saveState();
    renderAll();
    toast(mode === 'alignRow' ? '가로 균등 정렬 완료' : (mode === 'alignCol' ? '세로 균등 정렬 완료' : '8px 그리드 스냅 완료'));
  }

  function modFreeTable(action) {
    const it = getSelectedFree();
    if (!it || it.type !== 'table') return;
    pushUndo();
    const cols = (it.headers || []).length || 3;
    if (action === 'addRow') it.rows.push(new Array(cols).fill('내용'));
    else if (action === 'delRow' && it.rows.length > 1) it.rows.pop();
    else if (action === 'addCol') { it.headers.push(`항목 ${cols + 1}`); it.rows.forEach((r) => r.push('-')); }
    else if (action === 'delCol' && cols > 2) { it.headers.pop(); it.rows.forEach((r) => r.pop()); if (it.highlightCol >= it.headers.length) it.highlightCol = -1; }
    saveState();
    renderAll();
  }

  /* ==================== MINI-EXCEL DATA & TABLE EDITOR ==================== */
  function openDataEditor(targetKey) {
    if (!state.initialized) init();
    hideFloatTooltip();
    ensureModals();
    const sl = currentSlide();
    if (!sl) return;
    let key = targetKey;
    if (!key) {
      const sel = getSelectedFree();
      if (sel?.type === 'chart') key = 'freeChart';
      else if (sel?.type === 'table') key = 'freeTable';
      else if (sl.type === 'chart') key = 'slideChart';
      else if (sl.type === 'dual_chart') key = 'dualLeft';
      else { toast('편집할 그래프나 표를 먼저 클릭하세요.'); return; }
    }
    const chCtrl = document.getElementById('hsDataChartControls');
    const chBtns = document.getElementById('hsDataChartRowBtns');
    const tbCtrl = document.getElementById('hsDataTableControls');
    const titleEl = document.getElementById('hsDataModalTitle');
    const pasteBox = document.getElementById('hsDataPasteBox');
    if (pasteBox) pasteBox.value = '';

    if (key === 'freeTable') {
      const it = getSelectedFree();
      if (!it || it.type !== 'table') { toast('편집할 표를 먼저 선택하세요.'); return; }
      state.dataEditTarget = { kind: 'freeTable', id: it.id };
      state.dataEditTableHeaders = (it.headers || ['구분', '값']).slice();
      state.dataEditTableRows = (it.rows || []).map((r) => r.slice());
      state.dataEditHlIdx = typeof it.highlightCol === 'number' ? it.highlightCol : -1;
      if (titleEl) titleEl.textContent = '자유 표 편집 (엑셀 복붙 지원)';
      if (chCtrl) chCtrl.style.display = 'none';
      if (chBtns) chBtns.style.display = 'none';
      if (tbCtrl) tbCtrl.style.display = 'flex';
      renderDataEditorGrid();
    } else {
      let src = null;
      if (key === 'freeChart') {
        const it = getSelectedFree();
        if (!it || it.type !== 'chart') { toast('편집할 자유 그래프를 먼저 선택하세요.'); return; }
        src = it;
        state.dataEditTarget = { kind: 'freeChart', id: it.id };
      } else if (key === 'slideChart') {
        src = sl;
        state.dataEditTarget = { kind: 'slideChart' };
      } else if (key === 'dualLeft') {
        src = sl.leftChart || (sl.leftChart = { chartType: 'bar', chartTitle: '좌측 그래프', labels: ['1Q', '2Q', '3Q'], values: [30, 50, 70] });
        state.dataEditTarget = { kind: 'dualLeft' };
      } else if (key === 'dualRight') {
        src = sl.rightChart || (sl.rightChart = { chartType: 'donut', chartTitle: '우측 그래프', labels: ['A', 'B', 'C'], values: [50, 30, 20] });
        state.dataEditTarget = { kind: 'dualRight' };
      }
      const labels = Array.isArray(src.labels) ? src.labels : ['1Q', '2Q', '3Q', '4Q'];
      const values = Array.isArray(src.values) ? src.values : [30, 50, 40, 80];
      state.dataEditRows = labels.map((l, i) => ({ label: String(l), value: Number(values[i] ?? 0) }));
      state.dataEditHlIdx = typeof src.highlightIdx === 'number' ? src.highlightIdx : -1;
      if (titleEl) titleEl.textContent = '그래프 데이터 미니 엑셀 편집';
      if (chCtrl) chCtrl.style.display = 'flex';
      if (chBtns) chBtns.style.display = 'flex';
      if (tbCtrl) tbCtrl.style.display = 'none';
      const ct = document.getElementById('hsDataChartType');
      const ttl = document.getElementById('hsDataChartTitle');
      const un = document.getElementById('hsDataChartUnit');
      if (ct) ct.value = src.chartType || 'bar';
      if (ttl) ttl.value = src.chartTitle || '';
      if (un) un.value = src.unit || '';
      renderDataEditorGrid();
    }
    document.getElementById('hsDataEditorModal')?.classList.add('open');
  }

  function renderDataEditorGrid() {
    const wrap = document.getElementById('hsDataGridWrap');
    if (!wrap) return;
    if (state.dataEditTarget?.kind === 'freeTable') {
      const hlSel = document.getElementById('hsDataHlCol');
      if (hlSel) {
        hlSel.innerHTML = `<option value="-1" ${state.dataEditHlIdx === -1 ? 'selected' : ''}>강조 열 없음</option>`
          + state.dataEditTableHeaders.map((h, i) => `<option value="${i}" ${state.dataEditHlIdx === i ? 'selected' : ''}>강조: ${i + 1}열</option>`).join('');
        hlSel.onchange = (e) => { state.dataEditHlIdx = Number(e.target.value); };
      }
      wrap.innerHTML = `<table class="hs-de-table">
        <thead><tr>${state.dataEditTableHeaders.map((h, ci) => `<th><input value="${esc(h)}" oninput="NewtHtmlSlides._deSetTblCell('h',${ci},this.value)"/></th>`).join('')}</tr></thead>
        <tbody>${state.dataEditTableRows.map((row, ri) => `<tr>${state.dataEditTableHeaders.map((_, ci) => `<td><input value="${esc(row[ci] ?? '')}" oninput="NewtHtmlSlides._deSetTblCell(${ri},${ci},this.value)"/></td>`).join('')}</tr>`).join('')}</tbody>
      </table>`;
      return;
    }
    wrap.innerHTML = `<table class="hs-de-table">
      <thead><tr><th style="width:42px;">강조</th><th>항목 (라벨)</th><th style="width:130px;">수치</th><th style="width:52px;">삭제</th></tr></thead>
      <tbody>${state.dataEditRows.map((r, i) => `
        <tr>
          <td style="text-align:center;"><button type="button" class="hs-de-star${state.dataEditHlIdx === i ? ' on' : ''}" onclick="NewtHtmlSlides._setDataHl(${i})" title="이 막대만 스포트라이트 강조">★</button></td>
          <td><input value="${esc(r.label)}" oninput="NewtHtmlSlides._deSetChartRow(${i},'label',this.value)"/></td>
          <td><input type="number" step="any" value="${r.value}" oninput="NewtHtmlSlides._deSetChartRow(${i},'value',this.value)"/></td>
          <td style="text-align:center;"><button type="button" class="hs-btn" style="height:24px;padding:0 6px;color:#b91c1c;" onclick="NewtHtmlSlides.delDataEditorRow(${i})">×</button></td>
        </tr>`).join('')}</tbody>
    </table>`;
  }

  function _deSetChartRow(idx, field, val) {
    if (!state.dataEditRows[idx]) return;
    state.dataEditRows[idx][field] = field === 'value' ? (parseFloat(val) || 0) : val;
  }
  function _setDataHl(idx) {
    state.dataEditHlIdx = (state.dataEditHlIdx === idx) ? -1 : idx;
    renderDataEditorGrid();
  }
  function _deSetTblCell(rKey, ci, val) {
    if (rKey === 'h') state.dataEditTableHeaders[ci] = val;
    else if (state.dataEditTableRows[rKey]) state.dataEditTableRows[rKey][ci] = val;
  }
  function _deModTable(act) {
    const cols = state.dataEditTableHeaders.length || 2;
    if (act === 'addRow') state.dataEditTableRows.push(new Array(cols).fill(''));
    else if (act === 'delRow' && state.dataEditTableRows.length > 1) state.dataEditTableRows.pop();
    else if (act === 'addCol') { state.dataEditTableHeaders.push(`열 ${cols + 1}`); state.dataEditTableRows.forEach((r) => r.push('')); }
    else if (act === 'delCol' && cols > 2) { state.dataEditTableHeaders.pop(); state.dataEditTableRows.forEach((r) => r.pop()); if (state.dataEditHlIdx >= state.dataEditTableHeaders.length) state.dataEditHlIdx = -1; }
    renderDataEditorGrid();
  }
  function addDataEditorRow() {
    state.dataEditRows.push({ label: `항목 ${state.dataEditRows.length + 1}`, value: 50 });
    renderDataEditorGrid();
  }
  function delDataEditorRow(idx) {
    if (state.dataEditRows.length <= 1) { toast('최소 1행은 필요합니다.'); return; }
    state.dataEditRows.splice(idx, 1);
    if (state.dataEditHlIdx === idx) state.dataEditHlIdx = -1;
    else if (state.dataEditHlIdx > idx) state.dataEditHlIdx--;
    renderDataEditorGrid();
  }
  function parseDataEditorPaste() {
    const raw = (document.getElementById('hsDataPasteBox')?.value || '').trim();
    if (!raw) { toast('붙여넣을 데이터를 입력하세요.'); return; }
    const lines = raw.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    const parsed = lines.map((line) => line.includes('\t') ? line.split('\t') : line.split(',')).map((cols) => cols.map((c) => c.trim()));
    if (!parsed.length) return;
    if (state.dataEditTarget?.kind === 'freeTable') {
      const maxCols = Math.max(2, ...parsed.map((r) => r.length));
      state.dataEditTableHeaders = Array.from({ length: maxCols }, (_, i) => parsed[0][i] || `열 ${i + 1}`);
      state.dataEditTableRows = parsed.slice(1).map((r) => Array.from({ length: maxCols }, (_, i) => r[i] || ''));
      if (!state.dataEditTableRows.length) state.dataEditTableRows.push(new Array(maxCols).fill(''));
    } else {
      state.dataEditRows = parsed.map((cols) => ({
        label: cols[0] || '항목',
        value: parseFloat(String(cols[1] || '0').replace(/[^0-9.\-]/g, '')) || 0,
      })).filter((r) => r.label);
    }
    renderDataEditorGrid();
    toast(`${parsed.length}행 붙여넣기 완료! [적용하기]를 눌러 반영하세요.`);
  }
  function applyDataEditor() {
    const sl = currentSlide();
    if (!sl || !state.dataEditTarget) return;
    pushUndo();
    if (state.dataEditTarget.kind === 'freeTable') {
      const it = getFreeItemById(state.dataEditTarget.id);
      if (it) {
        it.headers = state.dataEditTableHeaders.slice();
        it.rows = state.dataEditTableRows.map((r) => r.slice());
        it.highlightCol = state.dataEditHlIdx;
      }
    } else {
      let dst = null;
      if (state.dataEditTarget.kind === 'freeChart') dst = getFreeItemById(state.dataEditTarget.id);
      else if (state.dataEditTarget.kind === 'slideChart') dst = sl;
      else if (state.dataEditTarget.kind === 'dualLeft') dst = sl.leftChart;
      else if (state.dataEditTarget.kind === 'dualRight') dst = sl.rightChart;
      if (dst) {
        dst.chartType = document.getElementById('hsDataChartType')?.value || dst.chartType || 'bar';
        dst.chartTitle = document.getElementById('hsDataChartTitle')?.value ?? dst.chartTitle;
        dst.unit = document.getElementById('hsDataChartUnit')?.value ?? dst.unit;
        dst.labels = state.dataEditRows.map((r) => r.label);
        dst.values = state.dataEditRows.map((r) => Number(r.value) || 0);
        dst.highlightIdx = state.dataEditHlIdx;
      }
    }
    saveState();
    closeModals();
    renderAll();
    toast('데이터가 슬라이드에 반영되었습니다.');
  }

  /* ==================== 48 VECTOR ICON GALLERY ==================== */
  function openIconGallery() {
    if (!state.initialized) init();
    hideFloatTooltip();
    ensureModals();
    renderIconGallery();
    document.getElementById('hsIconModal')?.classList.add('open');
  }
  function renderIconGallery() {
    const catBar = document.getElementById('hsIconCats');
    const grid = document.getElementById('hsIconGrid');
    if (!catBar || !grid || !C().ICON_PRESETS) return;
    const theme = getActiveTheme();
    catBar.innerHTML = C().ICON_CATEGORIES.map((cat) =>
      `<button type="button" class="hs-cat-pill${state.iconGalleryCat === cat ? ' active' : ''}" onclick="NewtHtmlSlides._setIconCat('${esc(cat)}')">${esc(cat)}</button>`
    ).join('');
    const list = state.iconGalleryCat === '전체'
      ? C().ICON_PRESETS
      : C().ICON_PRESETS.filter((ic) => ic.category === state.iconGalleryCat);
    grid.innerHTML = list.map((ic) => `
      <button type="button" class="hs-icon-card" onclick="NewtHtmlSlides._pickIcon('${esc(ic.id)}')" title="${esc(ic.name)}">
        <div class="hs-icon-prev" style="background:${theme.accentSoft || '#eef2ff'};">${C().renderIconSvg(ic.id, theme.accent || '#2563eb')}</div>
        <span>${esc(ic.name)}</span>
      </button>`).join('');
  }
  function _setIconCat(cat) { state.iconGalleryCat = cat; renderIconGallery(); }
  function _pickIcon(iconId) {
    closeModals();
    const sel = getSelectedFree();
    if (sel && sel.type === 'icon') {
      pushUndo();
      sel.iconId = iconId;
      saveState();
      renderAll();
      toast('아이콘이 변경되었습니다.');
    } else {
      addFreeItem('icon', { iconId });
    }
  }

  function toggleCurrentVariant() {
    const sl = currentSlide();
    if (!sl) return;
    updateSlideField('variant', sl.variant === 'inverted' ? 'default' : 'inverted');
  }

  function setDeckFooter(val) { state.deck.footer = val; saveState(); renderAll(); }
  function setShowNumbers(flag) { state.deck.showNumbers = Boolean(flag); saveState(); renderAll(); }
  function setNotes(val) { const sl = currentSlide(); if (sl) { sl.notes = val; saveState(); } }
  function updateSlideField(field, val) { const sl = currentSlide(); if (!sl) return; pushUndo(); sl[field] = val; saveState(); renderAll(); }

  function updateChartCsv(field, csvStr) {
    const sl = currentSlide();
    if (!sl) return;
    pushUndo();
    const parts = String(csvStr || '').split(',').map((s) => s.trim()).filter(Boolean);
    sl[field] = field === 'values' ? parts.map((v) => parseFloat(v) || 0) : parts;
    saveState();
    renderStage(); renderRail(); fitStageAndThumbs();
  }

  function updateDualChart(sideKey, prop, val) {
    const sl = currentSlide(); if (!sl) return;
    pushUndo();
    if (!sl[sideKey]) sl[sideKey] = { chartType: 'bar', chartTitle: '그래프', labels: ['A', 'B', 'C'], values: [20, 40, 30] };
    sl[sideKey][prop] = val;
    saveState(); renderAll();
  }

  function updateDualChartCsv(sideKey, field, csvStr) {
    const sl = currentSlide(); if (!sl) return;
    pushUndo();
    if (!sl[sideKey]) sl[sideKey] = { chartType: 'bar', chartTitle: '그래프', labels: [], values: [] };
    const parts = String(csvStr || '').split(',').map((s) => s.trim()).filter(Boolean);
    sl[sideKey][field] = field === 'values' ? parts.map((v) => parseFloat(v) || 0) : parts;
    saveState(); renderAll();
  }

  function modTable(action) {
    const sl = currentSlide();
    if (!sl || sl.type !== 'table') return;
    pushUndo();
    const cols = sl.headers.length || 3;
    if (action === 'addRow') sl.rows.push(new Array(cols).fill('내용'));
    else if (action === 'delRow' && sl.rows.length > 1) sl.rows.pop();
    else if (action === 'addCol') { sl.headers.push(`항목 ${cols + 1}`); sl.rows.forEach((r) => r.push('-')); }
    else if (action === 'delCol' && cols > 2) { sl.headers.pop(); sl.rows.forEach((r) => r.pop()); if (sl.highlightCol >= sl.headers.length) sl.highlightCol = -1; }
    saveState(); renderAll();
  }

  function modList(field, op) {
    const sl = currentSlide();
    if (!sl) return;
    if (!Array.isArray(sl[field])) sl[field] = [];
    pushUndo();
    if (op === 'add') {
      const n = String(sl[field].length + 1).padStart(2, '0');
      if (field === 'metrics' && sl[field].length < 4) sl[field].push({ label: '새 지표', value: '0%', delta: '+0%', trend: 'flat', note: '설명 입력' });
      else if (field === 'items' && sl[field].length < 6) sl[field].push({ num: n, title: `새 항목 ${n}`, desc: '간략한 설명' });
      else if (field === 'steps' && sl[field].length < 5) sl[field].push({ num: n, title: `단계 ${n}`, desc: '실행 내용' });
      else if (field === 'milestones' && sl[field].length < 5) sl[field].push({ date: `${sl[field].length + 1}Q`, title: '새 단계', desc: '산출물' });
      else if (field === 'tasks' && sl[field].length < 7) sl[field].push({ task: '새 실행 과제', owner: '담당팀', due: '03.15', status: '예정' });
    } else if (op === 'del' && sl[field].length > 1) sl[field].pop();
    saveState(); renderAll();
  }

  function openTemplateModal() {
    if (!state.initialized) init();
    hideFloatTooltip();
    ensureModals();
    const grid = document.getElementById('hsTplGrid');
    if (grid) {
      grid.innerHTML = C().getStarterTemplates().map((tpl) => {
        const th = C().THEMES[tpl.theme] || C().THEMES.navy;
        return `<button type="button" class="hs-tpl-card" onclick="NewtHtmlSlides.applyTemplate('${tpl.id}')">
          <div class="hs-tpl-swatch" style="background:linear-gradient(90deg,${th.primary},${th.accent});"></div>
          <strong>${esc(tpl.name)}</strong><p>${esc(tpl.desc)}</p></button>`;
      }).join('');
    }
    document.getElementById('hsTemplateModal')?.classList.add('open');
  }

  function applyTemplate(tplId) {
    const tpl = C().getStarterTemplates().find((t) => t.id === tplId);
    if (!tpl) return;
    pushUndo();
    state.deck = tpl.build();
    state.currentIdx = 0;
    state.selectedTarget = null;
    const ti = document.getElementById('docTitleInput');
    if (ti) ti.value = state.deck.title;
    saveState(); closeModals(); renderAll();
    toast(`'${tpl.name}' 템플릿이 적용되었습니다.`);
  }

  function createNewDeck() {
    if (!confirm('현재 HTML 슬라이드를 초기화하고 새 프레젠테이션을 만드시겠습니까?')) return;
    pushUndo();
    state.deck = {
      title: '새_HTML_프레젠테이션', theme: 'navy', footer: 'NewtOffice HTML Slides', showNumbers: true,
      slides: [C().createSlide('cover'), C().createSlide('agenda'), C().createSlide('closing')],
    };
    state.currentIdx = 0;
    state.selectedTarget = null;
    const ti = document.getElementById('docTitleInput');
    if (ti) ti.value = state.deck.title;
    saveState(); renderAll();
  }

  function getStandaloneHtml() {
    if (!state.initialized) init();
    const ti = document.getElementById('docTitleInput');
    if (ti && ti.value.trim()) state.deck.title = ti.value.trim();
    return R().buildStandaloneHtml(state.deck);
  }

  function exportHtml() {
    const html = getStandaloneHtml();
    const title = (state.deck?.title || 'presentation').trim() || 'presentation';
    const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
    if (typeof root.triggerBlobDownload === 'function') root.triggerBlobDownload(blob, `${title}.html`);
    else { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `${title}.html`; a.click(); }
    toast(`'${title}.html' 단일 파일 저장 완료! (오프라인 발표·재편집 가능)`);
  }

  function importHtmlString(htmlStr, fallbackTitle) {
    if (!state.initialized) init();
    const m = String(htmlStr || '').match(/<script[^>]*id=["']newtslides-deck-data["'][^>]*>([\s\S]*?)<\/script>/i);
    if (!m) return false;
    try {
      const parsed = JSON.parse(m[1].replace(/<\\\//g, '</'));
      if (!parsed || !Array.isArray(parsed.slides) || !parsed.slides.length) return false;
      pushUndo();
      state.deck = parsed;
      state.currentIdx = 0;
      state.selectedTarget = null;
      const ti = document.getElementById('docTitleInput');
      if (ti) ti.value = parsed.title || fallbackTitle || 'HTML_슬라이드';
      saveState(); renderAll();
      toast(`HTML 슬라이드 '${ti?.value || '덱'}' (${parsed.slides.length}장) 열기 완료!`);
      return true;
    } catch (_) { return false; }
  }

  /* ==================== AI GENERATOR ==================== */
  function openAiModal(prefill = '') {
    if (!state.initialized) init();
    hideFloatTooltip();
    ensureModals();
    const ta = document.getElementById('hsAiPrompt');
    if (ta && prefill) ta.value = prefill;
    const th = document.getElementById('hsAiTheme');
    if (th && state.deck?.theme) th.value = state.deck.theme;
    const st = document.getElementById('hsAiStatus');
    if (st) st.textContent = '';
    document.getElementById('hsAiModal')?.classList.add('open');
  }
  function setAiEngine(eng) {
    state.aiEngine = eng === 'agy' ? 'agy' : 'fast';
    document.getElementById('hsAiEngFast')?.classList.toggle('active', state.aiEngine === 'fast');
    document.getElementById('hsAiEngAgy')?.classList.toggle('active', state.aiEngine === 'agy');
  }
  function loadSourceFromWord() {
    const ed = document.getElementById('wordPageEditor');
    const txt = (ed?.innerText || '').trim().slice(0, 10000);
    if (!txt) { toast('Word 문서에 내용이 없습니다.'); return; }
    document.getElementById('hsAiPrompt').value = `아래 Word 보고서를 핵심 발표용 HTML 슬라이드로 재구성해 주세요:\n\n${txt}`;
    toast('Word 본문을 불러왔습니다.');
  }
  function loadSourceFromExcel() {
    if (typeof excelSheets === 'undefined' || !excelSheets.length) { toast('Excel 시트가 없습니다.'); return; }
    const sh = excelSheets[typeof activeSheetIdx !== 'undefined' ? activeSheetIdx : 0] || excelSheets[0];
    const lines = [];
    for (let r = 0; r < Math.min(sh.rows || 30, 30); r++) {
      const row = []; let any = false;
      for (let c = 0; c < Math.min(sh.cols || 10, 10); c++) {
        const val = typeof formatDisplayValue === 'function' ? formatDisplayValue(sh, r, c) : (sh.cells[`${r},${c}`]?.raw || '');
        if (val) any = true; row.push(val);
      }
      if (any) lines.push(row.join(' | '));
    }
    document.getElementById('hsAiPrompt').value = `아래 Excel 표(${sh.name}) 데이터를 KPI·차트·비교표 슬라이드로 구성해 주세요:\n\n${lines.join('\n')}`;
    toast(`Excel '${sh.name}' 표 데이터를 불러왔습니다.`);
  }
  function convertFromWord() { openAiModal(); loadSourceFromWord(); }
  function convertFromExcel() { openAiModal(); loadSourceFromExcel(); }

  async function runAiGenerate() {
    const prompt = (document.getElementById('hsAiPrompt')?.value || '').trim();
    const count = Number(document.getElementById('hsAiCount')?.value || 7);
    const theme = document.getElementById('hsAiTheme')?.value || 'navy';
    const status = document.getElementById('hsAiStatus');
    const btn = document.getElementById('hsAiSubmitBtn');
    if (!prompt) { toast('주제나 내용을 입력해 주세요.'); return; }
    if (!root.OfficeHubAPI) { toast('홈서버 AI API가 연결되어 있지 않습니다.'); return; }
    if (btn) btn.disabled = true;
    if (status) status.textContent = 'AI가 슬라이드 구성과 차트·표 데이터를 설계 중입니다 (약 10~25초)...';
    try {
      const res = await root.OfficeHubAPI.apiFetch('/api/office/slides-generate', {
        method: 'POST', body: JSON.stringify({ prompt, slide_count: count, theme, engine: state.aiEngine }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.detail || `HTTP ${res.status}`);
      pushUndo();
      state.deck = { title: data.title || 'AI 프레젠테이션', theme: data.theme || theme, footer: data.title || 'NewtOffice HTML Slides', showNumbers: true, slides: data.slides };
      state.currentIdx = 0; state.selectedTarget = null;
      const ti = document.getElementById('docTitleInput'); if (ti) ti.value = state.deck.title;
      saveState(); closeModals(); renderAll();
      toast(`AI 슬라이드 ${data.slides.length}장 생성 완료!`);
    } catch (err) {
      if (status) status.textContent = `생성 실패: ${err.message}`;
    } finally { if (btn) btn.disabled = false; }
  }

  /* ==================== PRESENTER ==================== */
  function startPresentation(fromStart = false) {
    if (!state.initialized) init();
    ensureModals();
    state.presIdx = fromStart ? 0 : state.currentIdx;
    state.presStartTs = Date.now();
    clearInterval(state.presTimerId);
    state.presTimerId = setInterval(() => {
      const el = document.getElementById('hsPresTimer'); if (!el) return;
      const sec = Math.floor((Date.now() - state.presStartTs) / 1000);
      el.textContent = `${String(Math.floor(sec / 60)).padStart(2, '0')}:${String(sec % 60).padStart(2, '0')}`;
    }, 1000);
    const pres = document.getElementById('hsPresenter');
    pres?.classList.add('open'); pres?.requestFullscreen?.().catch(() => {});
    renderPresenterSlide();
  }
  function closePresentation() {
    clearInterval(state.presTimerId); state.presTimerId = null; state.presLaser = false;
    hideFloatTooltip();
    document.getElementById('hsPresenter')?.classList.remove('open', 'laser-on');
    document.getElementById('hsPresOverview')?.classList.remove('open');
    if (document.fullscreenElement) document.exitFullscreen?.().catch(() => {});
  }
  function stepPres(delta) {
    const next = state.presIdx + delta;
    if (next < 0 || next >= state.deck.slides.length) return;
    hideFloatTooltip();
    state.presIdx = next; renderPresenterSlide();
  }
  function renderPresenterSlide() {
    const stage = document.getElementById('hsPresStage');
    const sl = state.deck.slides[state.presIdx];
    if (!stage || !sl) return;
    stage.innerHTML = R().renderSlideHtml(sl, state.deck, state.presIdx, state.deck.slides.length, false, null);
    const pBtn = document.getElementById('hsPresTipBtn');
    if (pBtn) pBtn.textContent = getTooltipConfig().enabled ? '주석 ON(T)' : '주석 OFF(T)';
    const slideEl = stage.querySelector('.ns-slide');
    const scale = Math.min(window.innerWidth / 1280, window.innerHeight / 720);
    if (slideEl) slideEl.style.transform = `scale(${scale})`;
    const total = state.deck.slides.length;
    document.getElementById('hsPresCounter').textContent = `${state.presIdx + 1} / ${total}`;
    document.getElementById('hsPresProgress').style.width = `${((state.presIdx + 1) / total) * 100}%`;
    document.getElementById('hsPresNotes').textContent = `노트: ${sl.notes || '발표자 노트가 없습니다.'}`;
  }
  function togglePresNotes() { state.presNotesOpen = !state.presNotesOpen; document.getElementById('hsPresNotes')?.classList.toggle('open', state.presNotesOpen); }
  function togglePresLaser() { state.presLaser = !state.presLaser; document.getElementById('hsPresenter')?.classList.toggle('laser-on', state.presLaser); }
  function togglePresOverview() {
    const ov = document.getElementById('hsPresOverview'); if (!ov) return;
    ov.classList.toggle('open'); if (!ov.classList.contains('open')) return;
    const grid = document.getElementById('hsPresOvGrid'); grid.innerHTML = '';
    const total = state.deck.slides.length;
    state.deck.slides.forEach((s, i) => {
      const card = document.createElement('div');
      card.className = `hs-pres-ov-item${i === state.presIdx ? ' cur' : ''}`;
      card.innerHTML = R().renderSlideHtml(s, state.deck, i, total, false, null);
      card.onclick = () => { state.presIdx = i; ov.classList.remove('open'); renderPresenterSlide(); };
      grid.appendChild(card);
    });
    requestAnimationFrame(() => {
      grid.querySelectorAll('.hs-pres-ov-item').forEach((card) => {
        const sl = card.querySelector('.ns-slide');
        if (sl && card.clientWidth > 0) sl.style.transform = `scale(${card.clientWidth / 1280})`;
      });
    });
  }

  root.NewtHtmlSlides = {
    init, onEnterMode, setExternalZoom, undo, redo,
    openLayoutPicker, openTemplateModal, openAiModal, closeModals,
    addSlide, reorderSlide, convertSlideType, moveSlide, duplicateSlide, deleteSlide,
    setTheme, toggleCurrentVariant, setSlideCustomBg, setDeckFooter, setShowNumbers, setNotes,
    updateSlideField, updateChartCsv, updateDualChart, updateDualChartCsv, modTable, modList, applyTemplate, createNewDeck,
    addFreeItem, triggerFreeImageUpload, applyStyleProp, nudgeFontSize, toggleStyleFlag,
    updateFreeProp, updateFreeChartCsv, reorderSelectedFree, alignSelectedFree,
    copySelectedFree, cutSelectedFree, pasteFreeItem, duplicateSelectedFree, deleteSelectedFree,
    resetSelectedBindStyle, hideSelectedBox, clearSelection,
    openShapeGallery, addShapePreset, convertSelectedToShape,
    togglePointEditMode, exitPointEditMode, toggleShapeSmooth, toggleShapeClosed,
    toggleVertexCurve, deleteSelectedVertex, flipSelectedShape, setShapeDash, toggleShapeArrow,
    startDrawShapeMode, finishDrawShapeMode, cancelDrawShapeMode,
    _setShapeCat, _pickShape,
    openPaletteStudio, previewCustomPalette, applyCustomPalette, setDesignSystem, toggleMeshBg,
    unifyDeckColors, autoPolishSlide, tidyCurrentSlideItems, modFreeTable,
    openDataEditor, addDataEditorRow, delDataEditorRow, parseDataEditorPaste, applyDataEditor,
    _deSetChartRow, _setDataHl, _deSetTblCell, _deModTable,
    openIconGallery, _setIconCat, _pickIcon,
    getTooltipConfig, updateTooltipConfig, toggleTooltipsEnabled, toggleTooltipBadge,
    setSelectedTooltip, clearSelectedTooltip, openTooltipEditor, openTooltipSettings,
    saveTooltipModal, openTooltipManager, jumpToTooltip, deleteTooltipAt, hideFloatTooltip,
    getStandaloneHtml, exportHtml, importHtmlString,
    setAiEngine, loadSourceFromWord, loadSourceFromExcel, convertFromWord, convertFromExcel, runAiGenerate,
    startPresentation, closePresentation, stepPres, togglePresNotes, togglePresLaser, togglePresOverview,
    _setPickerCat, _pickLayout,
    _getState: () => ({
      title: state.deck?.title || '',
      theme: state.deck?.theme || 'navy',
      themeCount: Object.keys(C().THEMES || {}).length,
      iconCount: (C().ICON_PRESETS || []).length,
      designSystem: getDesignSystem(),
      customTheme: state.deck?.customTheme || null,
      slideCount: state.deck?.slides?.length || 0,
      currentIdx: state.currentIdx,
      currentType: currentSlide()?.type || '',
      freeCount: (currentSlide()?.freeItems || []).length,
      selectedTarget: state.selectedTarget,
      pointEditMode: state.pointEditMode,
      drawMode: state.drawMode,
      shapePresetCount: (C().SHAPE_PRESETS || []).length,
      tooltipConfig: getTooltipConfig(),
      tooltipCount: collectDeckTooltips().length,
    }),
  };
})(typeof window !== 'undefined' ? window : globalThis);
