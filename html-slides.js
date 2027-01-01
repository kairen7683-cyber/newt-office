/* NewtOffice Modular HTML Presentation Studio Controller (v26)
 * Exposes window.NewtHtmlSlides — completely decoupled from app.js internals.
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
    pickerMode: 'add', // 'add' | 'convert'
    pickerCat: '전체',
    aiEngine: 'fast',
    presIdx: 0,
    presTimerId: null,
    presStartTs: 0,
    presNotesOpen: false,
    presLaser: false,
    fitObserver: null,
  };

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

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state.deck));
    } catch (_) {}
    if (typeof root.markAutoSaved === 'function') root.markAutoSaved();
    window.dispatchEvent(new CustomEvent('newoffice:dirty', { detail: { mode: 'slides' } }));
  }

  function pushUndo() {
    try {
      state.undoStack.push(JSON.stringify({ deck: state.deck, currentIdx: state.currentIdx }));
      if (state.undoStack.length > 40) state.undoStack.shift();
      state.redoStack = [];
    } catch (_) {}
  }

  function undo() {
    if (!state.undoStack.length) { toast('실행 취소할 슬라이드 작업이 없습니다.'); return; }
    state.redoStack.push(JSON.stringify({ deck: state.deck, currentIdx: state.currentIdx }));
    const snap = JSON.parse(state.undoStack.pop());
    state.deck = snap.deck;
    state.currentIdx = Math.max(0, Math.min((state.deck.slides || []).length - 1, snap.currentIdx || 0));
    saveState();
    renderAll();
  }

  function redo() {
    if (!state.redoStack.length) { toast('다시 실행할 슬라이드 작업이 없습니다.'); return; }
    state.undoStack.push(JSON.stringify({ deck: state.deck, currentIdx: state.currentIdx }));
    const snap = JSON.parse(state.redoStack.pop());
    state.deck = snap.deck;
    state.currentIdx = Math.max(0, Math.min((state.deck.slides || []).length - 1, snap.currentIdx || 0));
    saveState();
    renderAll();
  }

  function currentSlide() {
    return (state.deck?.slides || [])[state.currentIdx] || null;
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
    const tpl = C().getStarterTemplates()[0];
    state.deck = tpl.build();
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
    if (document.getElementById('newtHtmlSlidesCoreCss')) return;
    const st = document.createElement('style');
    st.id = 'newtHtmlSlidesCoreCss';
    st.textContent = R().SLIDE_CORE_CSS;
    document.head.appendChild(st);
  }

  function buildShellMarkup() {
    const themeOpts = Object.values(C().THEMES)
      .map((t) => `<option value="${t.id}">${t.name}</option>`)
      .join('');
    return `
      <div class="hs-shell">
        <div class="hs-toolbar">
          <div class="hs-tb-group">
            <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.openLayoutPicker('add')">+ 슬라이드</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.openLayoutPicker('convert')">레이아웃 변경</button>
            <button type="button" class="hs-btn ai" onclick="NewtHtmlSlides.openAiModal()">AI 덱 생성</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.openTemplateModal()">템플릿</button>
          </div>
          <div class="hs-tb-group">
            <select id="hsThemeSelect" class="hs-select" title="전체 테마" onchange="NewtHtmlSlides.setTheme(this.value)">${themeOpts}</select>
            <button type="button" class="hs-btn icon-only" title="위로 이동" onclick="NewtHtmlSlides.moveSlide(-1)">▲</button>
            <button type="button" class="hs-btn icon-only" title="아래로 이동" onclick="NewtHtmlSlides.moveSlide(1)">▼</button>
            <button type="button" class="hs-btn icon-only" title="슬라이드 복제" onclick="NewtHtmlSlides.duplicateSlide()">⧉</button>
            <button type="button" class="hs-btn icon-only" title="슬라이드 삭제" style="color:#b91c1c;" onclick="NewtHtmlSlides.deleteSlide()">×</button>
          </div>
          <div class="hs-tb-group">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.exportHtml()">.html 저장</button>
            <button type="button" class="hs-btn primary" onclick="NewtHtmlSlides.startPresentation(false)">발표(F5)</button>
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
            <textarea id="hsAiPrompt" class="hs-insp-textarea" style="min-height:130px;" placeholder="예: 2027년 상반기 설비 자동화 투자 검토 보고서. 비용 절감 효과 28%, 리드타임 단축, 단계별 로드맵 포함해서 임원 보고용으로 만들어줘."></textarea>
          </div>
          <div class="hs-insp-grid2">
            <div>
              <label style="display:block;font-size:11.5px;font-weight:700;color:#475569;margin-bottom:4px;">슬라이드 장수</label>
              <select id="hsAiCount" class="hs-insp-select">
                <option value="5">5장 (간결 요약)</option>
                <option value="7" selected>7장 (표준 보고)</option>
                <option value="9">9장 (상세 분석)</option>
                <option value="12">12장 (종합 발표)</option>
              </select>
            </div>
            <div>
              <label style="display:block;font-size:11.5px;font-weight:700;color:#475569;margin-bottom:4px;">테마</label>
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
  }

  function closeModals() {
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

    const imgInput = document.getElementById('hsImgUploadInput');
    if (imgInput) {
      imgInput.addEventListener('change', (e) => {
        const file = e.target.files?.[0];
        e.target.value = '';
        if (!file) return;
        const reader = new FileReader();
        reader.onload = () => {
          const sl = currentSlide();
          if (!sl) return;
          pushUndo();
          sl.imageUrl = reader.result;
          saveState();
          renderAll();
        };
        reader.readAsDataURL(file);
      });
    }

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
        else if (e.key.toLowerCase() === 'l') togglePresLaser();
        else if (e.key === 'Escape') {
          const ov = document.getElementById('hsPresOverview');
          if (ov && ov.classList.contains('open')) ov.classList.remove('open');
          else closePresentation();
        }
        return;
      }
      if (typeof currentMode !== 'undefined' && currentMode === 'slides') {
        const active = document.activeElement;
        const editing = active && (active.tagName === 'INPUT' || active.tagName === 'TEXTAREA' || active.tagName === 'SELECT' || active.isContentEditable);
        if (e.key === 'F5') { e.preventDefault(); startPresentation(false); }
        else if (!editing && (e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z' && !e.shiftKey) { e.preventDefault(); undo(); }
        else if (!editing && (e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'y' || (e.key.toLowerCase() === 'z' && e.shiftKey))) { e.preventDefault(); redo(); }
      }
    });

    state.initialized = true;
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

  function renderStatusBar() {
    if (typeof currentMode === 'undefined' || currentMode !== 'slides') return;
    const ready = document.getElementById('statusReadyText');
    const ctx = document.getElementById('statusContextInfo');
    const met = document.getElementById('statusMetricsText');
    const total = state.deck?.slides?.length || 0;
    const sl = currentSlide();
    const def = sl ? C().getTypeDef(sl.type) : null;
    if (ready) ready.textContent = `슬라이드 ${state.currentIdx + 1} / ${total}`;
    if (ctx) ctx.textContent = `HTML 슬라이드 · ${C().THEMES[state.deck?.theme]?.name || '네이비'}`;
    if (met) met.textContent = def ? `${def.name} · 16:9` : '16:9';
  }

  function renderRail() {
    const list = document.getElementById('hsRailList');
    if (!list || !state.deck) return;
    list.innerHTML = '';
    const total = state.deck.slides.length;
    state.deck.slides.forEach((s, i) => {
      const row = document.createElement('div');
      row.className = `hs-thumb-row${i === state.currentIdx ? ' active' : ''}`;
      row.innerHTML = `<span class="hs-thumb-num">${i + 1}</span><div class="hs-thumb-card">${R().renderSlideHtml(s, state.deck, i, total, false)}</div>`;
      row.onclick = () => {
        state.currentIdx = i;
        renderAll();
      };
      list.appendChild(row);
    });
  }

  function renderStage() {
    const sizer = document.getElementById('hsStageSizer');
    const sl = currentSlide();
    if (!sizer || !sl) return;
    sizer.innerHTML = R().renderSlideHtml(sl, state.deck, state.currentIdx, state.deck.slides.length, true);

    const slideEl = sizer.querySelector('.ns-slide');
    if (slideEl) {
      slideEl.querySelectorAll('[data-bind]').forEach((node) => {
        node.addEventListener('input', () => {
          setByPath(sl, node.dataset.bind, node.innerText);
          saveState();
          // Debounce thumbnail refresh lightly
          clearTimeout(state._thTimer);
          state._thTimer = setTimeout(() => { renderRail(); fitStageAndThumbs(); }, 250);
        });
      });
      slideEl.querySelectorAll('[data-toggle-task]').forEach((btn) => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          const idx = Number(btn.dataset.toggleTask);
          const order = ['예정', '진행중', '완료'];
          const tk = sl.tasks && sl.tasks[idx];
          if (!tk) return;
          pushUndo();
          tk.status = order[(order.indexOf(tk.status) + 1) % order.length];
          saveState();
          renderStage();
          renderRail();
          fitStageAndThumbs();
        });
      });
      slideEl.querySelectorAll('[data-upload-img]').forEach((box) => {
        box.addEventListener('click', () => document.getElementById('hsImgUploadInput')?.click());
      });
    }

    const notesEl = document.getElementById('hsNotesInput');
    if (notesEl) notesEl.value = sl.notes || '';
  }

  function renderInspector() {
    const el = document.getElementById('hsInspector');
    const sl = currentSlide();
    if (!el || !sl) return;
    const def = C().getTypeDef(sl.type);
    let contextual = '';

    if (sl.type === 'chart') {
      contextual = `
        <div class="hs-insp-sec">
          <div class="hs-insp-title">차트 유형 · 데이터</div>
          <div class="hs-seg">
            ${[['bar', '막대'], ['hbar', '가로'], ['line', '선'], ['donut', '도넛']].map(([k, lbl]) =>
              `<button type="button" class="${(sl.chartType || 'bar') === k ? 'active' : ''}" onclick="NewtHtmlSlides.updateSlideField('chartType','${k}')">${lbl}</button>`
            ).join('')}
          </div>
          <label style="font-size:11px;font-weight:600;color:#475569;">항목 (쉼표 구분)</label>
          <input class="hs-insp-input" value="${esc((sl.labels || []).join(', '))}" onchange="NewtHtmlSlides.updateChartCsv('labels', this.value)"/>
          <label style="font-size:11px;font-weight:600;color:#475569;">값 (쉼표 구분)</label>
          <input class="hs-insp-input" value="${esc((sl.values || []).join(', '))}" onchange="NewtHtmlSlides.updateChartCsv('values', this.value)"/>
          <label style="font-size:11px;font-weight:600;color:#475569;">단위 (예: %, 억, 건)</label>
          <input class="hs-insp-input" value="${esc(sl.unit || '')}" onchange="NewtHtmlSlides.updateSlideField('unit', this.value)"/>
        </div>`;
    } else if (sl.type === 'table') {
      const colOpts = (sl.headers || []).map((h, i) => `<option value="${i}" ${sl.highlightCol === i ? 'selected' : ''}>${i + 1}열: ${esc(h.slice(0, 10))}</option>`).join('');
      contextual = `
        <div class="hs-insp-sec">
          <div class="hs-insp-title">표 구조 편집</div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('addRow')">+ 행 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('delRow')">- 행 삭제</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('addCol')">+ 열 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modTable('delCol')">- 열 삭제</button>
          </div>
          <label style="font-size:11px;font-weight:600;color:#475569;margin-top:4px;">강조 열</label>
          <select class="hs-insp-select" onchange="NewtHtmlSlides.updateSlideField('highlightCol', Number(this.value))">
            <option value="-1" ${sl.highlightCol === -1 ? 'selected' : ''}>강조 없음</option>${colOpts}
          </select>
        </div>`;
    } else if (sl.type === 'kpi') {
      contextual = `
        <div class="hs-insp-sec">
          <div class="hs-insp-title">KPI 카드 관리 (${(sl.metrics || []).length}개)</div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('metrics','add')">+ 지표 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('metrics','del')">- 마지막 삭제</button>
          </div>
        </div>`;
    } else if (sl.type === 'agenda') {
      contextual = `
        <div class="hs-insp-sec">
          <div class="hs-insp-title">목차 항목 (${(sl.items || []).length}개)</div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('items','add')">+ 항목 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('items','del')">- 마지막 삭제</button>
          </div>
        </div>`;
    } else if (sl.type === 'process') {
      contextual = `
        <div class="hs-insp-sec">
          <div class="hs-insp-title">단계 관리 (${(sl.steps || []).length}단계)</div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('steps','add')">+ 단계 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('steps','del')">- 마지막 삭제</button>
          </div>
        </div>`;
    } else if (sl.type === 'timeline') {
      contextual = `
        <div class="hs-insp-sec">
          <div class="hs-insp-title">마일스톤 (${(sl.milestones || []).length}개)</div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('milestones','add')">+ 단계 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('milestones','del')">- 마지막 삭제</button>
          </div>
        </div>`;
    } else if (sl.type === 'checklist') {
      contextual = `
        <div class="hs-insp-sec">
          <div class="hs-insp-title">실행 과제 (${(sl.tasks || []).length}개)</div>
          <div class="hs-insp-grid2">
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('tasks','add')">+ 과제 추가</button>
            <button type="button" class="hs-btn" onclick="NewtHtmlSlides.modList('tasks','del')">- 마지막 삭제</button>
          </div>
          <span style="font-size:11px;color:#64748b;">슬라이드 안의 상태 배지를 클릭해 완료/진행중/예정을 전환하세요.</span>
        </div>`;
    } else if (sl.type === 'image_split') {
      contextual = `
        <div class="hs-insp-sec">
          <div class="hs-insp-title">이미지 설정</div>
          <div class="hs-seg">
            <button type="button" class="${sl.side === 'left' ? 'active' : ''}" onclick="NewtHtmlSlides.updateSlideField('side','left')">이미지 좌측</button>
            <button type="button" class="${sl.side !== 'left' ? 'active' : ''}" onclick="NewtHtmlSlides.updateSlideField('side','right')">이미지 우측</button>
          </div>
          <button type="button" class="hs-btn primary" style="justify-content:center;" onclick="document.getElementById('hsImgUploadInput')?.click()">기기에서 이미지 업로드</button>
          <input class="hs-insp-input" placeholder="또는 이미지 URL 붙여넣기" value="${esc(sl.imageUrl && !sl.imageUrl.startsWith('data:') ? sl.imageUrl : '')}" onchange="NewtHtmlSlides.updateSlideField('imageUrl', this.value)"/>
        </div>`;
    }

    el.innerHTML = `
      <div class="hs-insp-sec">
        <div class="hs-insp-title">현재 슬라이드 유형</div>
        <div style="font-size:13.5px;font-weight:800;color:#0f172a;">${esc(def.name)}</div>
        <button type="button" class="hs-btn" style="justify-content:center;" onclick="NewtHtmlSlides.openLayoutPicker('convert')">레이아웃 유형 바꾸기 (16종)</button>
      </div>

      <div class="hs-insp-sec">
        <div class="hs-insp-title">슬라이드 배경 스타일</div>
        <div class="hs-seg">
          <button type="button" class="${sl.variant !== 'inverted' ? 'active' : ''}" onclick="NewtHtmlSlides.updateSlideField('variant','default')">기본</button>
          <button type="button" class="${sl.variant === 'inverted' ? 'active' : ''}" onclick="NewtHtmlSlides.updateSlideField('variant','inverted')">강조 다크</button>
        </div>
        <div class="hs-insp-title" style="margin-top:6px;">전환 효과</div>
        <select class="hs-insp-select" onchange="NewtHtmlSlides.updateSlideField('transition', this.value)">
          <option value="fade" ${sl.transition === 'fade' ? 'selected' : ''}>페이드</option>
          <option value="slide" ${sl.transition === 'slide' ? 'selected' : ''}>밀어내기</option>
          <option value="zoom" ${sl.transition === 'zoom' ? 'selected' : ''}>확대</option>
          <option value="none" ${sl.transition === 'none' ? 'selected' : ''}>없음</option>
        </select>
      </div>

      ${contextual}

      <div class="hs-insp-sec">
        <div class="hs-insp-title">덱 공통 설정</div>
        <label style="font-size:11px;font-weight:600;color:#475569;">바닥글 텍스트</label>
        <input class="hs-insp-input" value="${esc(state.deck?.footer || '')}" placeholder="예: 전략기획팀 · 대외비" onchange="NewtHtmlSlides.setDeckFooter(this.value)"/>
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
    requestAnimationFrame(() => fitStageAndThumbs());
  }

  /* ==================== ACTIONS ==================== */
  function openLayoutPicker(mode = 'add') {
    if (!state.initialized) init();
    ensureModals();
    state.pickerMode = mode;
    const title = document.getElementById('hsPickerTitle');
    if (title) title.textContent = mode === 'convert' ? '현재 슬라이드 레이아웃 변경 (16종)' : '새 슬라이드 유형 선택 (16종)';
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
    const list = state.pickerCat === '전체'
      ? C().SLIDE_TYPES
      : C().SLIDE_TYPES.filter((t) => t.category === state.pickerCat);
    grid.innerHTML = list.map((t) => `
      <button type="button" class="hs-picker-card" onclick="NewtHtmlSlides._pickLayout('${t.id}')">
        ${t.wireframeSvg}
        <strong>${esc(t.name)}</strong>
        <span>${esc(t.desc)}</span>
      </button>`).join('');
  }

  function _setPickerCat(cat) {
    state.pickerCat = cat;
    renderPickerModal();
  }

  function _pickLayout(typeId) {
    closeModals();
    if (state.pickerMode === 'convert') convertSlideType(typeId);
    else addSlide(typeId);
  }

  function addSlide(typeId = 'three_col') {
    if (!state.initialized) init();
    pushUndo();
    const s = C().createSlide(typeId);
    state.deck.slides.splice(state.currentIdx + 1, 0, s);
    state.currentIdx++;
    saveState();
    renderAll();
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
    if (old.notes) next.notes = old.notes;
    next.transition = old.transition || next.transition;
    state.deck.slides[state.currentIdx] = next;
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
    clone.id = `sl_${Date.now()}`;
    state.deck.slides.splice(state.currentIdx + 1, 0, clone);
    state.currentIdx++;
    saveState();
    renderAll();
  }

  function deleteSlide() {
    if (state.deck.slides.length <= 1) { toast('최소 1장의 슬라이드는 남아있어야 합니다.'); return; }
    pushUndo();
    state.deck.slides.splice(state.currentIdx, 1);
    state.currentIdx = Math.max(0, state.currentIdx - 1);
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

  function toggleCurrentVariant() {
    const sl = currentSlide();
    if (!sl) return;
    updateSlideField('variant', sl.variant === 'inverted' ? 'default' : 'inverted');
  }

  function setDeckFooter(val) {
    state.deck.footer = val;
    saveState();
    renderAll();
  }

  function setShowNumbers(flag) {
    state.deck.showNumbers = Boolean(flag);
    saveState();
    renderAll();
  }

  function setNotes(val) {
    const sl = currentSlide();
    if (!sl) return;
    sl.notes = val;
    saveState();
  }

  function updateSlideField(field, val) {
    const sl = currentSlide();
    if (!sl) return;
    pushUndo();
    sl[field] = val;
    saveState();
    renderAll();
  }

  function updateChartCsv(field, csvStr) {
    const sl = currentSlide();
    if (!sl) return;
    pushUndo();
    const parts = String(csvStr || '').split(',').map((s) => s.trim()).filter(Boolean);
    sl[field] = field === 'values' ? parts.map((v) => parseFloat(v) || 0) : parts;
    saveState();
    renderStage();
    renderRail();
    fitStageAndThumbs();
  }

  function modTable(action) {
    const sl = currentSlide();
    if (!sl || sl.type !== 'table') return;
    pushUndo();
    const cols = sl.headers.length || 3;
    if (action === 'addRow') sl.rows.push(new Array(cols).fill('내용'));
    else if (action === 'delRow' && sl.rows.length > 1) sl.rows.pop();
    else if (action === 'addCol') {
      sl.headers.push(`항목 ${cols + 1}`);
      sl.rows.forEach((r) => r.push('-'));
    } else if (action === 'delCol' && cols > 2) {
      sl.headers.pop();
      sl.rows.forEach((r) => r.pop());
      if (sl.highlightCol >= sl.headers.length) sl.highlightCol = -1;
    }
    saveState();
    renderAll();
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
    } else if (op === 'del' && sl[field].length > 1) {
      sl[field].pop();
    }
    saveState();
    renderAll();
  }

  /* ==================== TEMPLATES & RESET ==================== */
  function openTemplateModal() {
    if (!state.initialized) init();
    ensureModals();
    const grid = document.getElementById('hsTplGrid');
    if (grid) {
      grid.innerHTML = C().getStarterTemplates().map((tpl) => {
        const th = C().THEMES[tpl.theme] || C().THEMES.navy;
        return `<button type="button" class="hs-tpl-card" onclick="NewtHtmlSlides.applyTemplate('${tpl.id}')">
          <div class="hs-tpl-swatch" style="background:linear-gradient(90deg,${th.primary},${th.accent});"></div>
          <strong>${esc(tpl.name)}</strong>
          <p>${esc(tpl.desc)}</p>
        </button>`;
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
    const ti = document.getElementById('docTitleInput');
    if (ti) ti.value = state.deck.title;
    saveState();
    closeModals();
    renderAll();
    toast(`'${tpl.name}' 템플릿이 적용되었습니다.`);
  }

  function createNewDeck() {
    if (!confirm('현재 HTML 슬라이드를 초기화하고 새 프레젠테이션을 만드시겠습니까?')) return;
    pushUndo();
    state.deck = {
      title: '새_HTML_프레젠테이션',
      theme: 'navy',
      footer: 'NewtOffice HTML Slides',
      showNumbers: true,
      slides: [C().createSlide('cover'), C().createSlide('agenda'), C().createSlide('closing')],
    };
    state.currentIdx = 0;
    const ti = document.getElementById('docTitleInput');
    if (ti) ti.value = state.deck.title;
    saveState();
    renderAll();
  }

  /* ==================== EXPORT / IMPORT ==================== */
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
    if (typeof root.triggerBlobDownload === 'function') {
      root.triggerBlobDownload(blob, `${title}.html`);
    } else {
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `${title}.html`;
      a.click();
    }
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
      const ti = document.getElementById('docTitleInput');
      if (ti) ti.value = parsed.title || fallbackTitle || 'HTML_슬라이드';
      saveState();
      renderAll();
      toast(`HTML 슬라이드 '${ti?.value || '덱'}' (${parsed.slides.length}장) 열기 완료!`);
      return true;
    } catch (_) {
      return false;
    }
  }

  /* ==================== AI DECK GENERATOR & CONVERTERS ==================== */
  function openAiModal(prefill = '') {
    if (!state.initialized) init();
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
    const ta = document.getElementById('hsAiPrompt');
    if (ta) ta.value = `아래 Word 보고서를 핵심 발표용 HTML 슬라이드로 재구성해 주세요:\n\n${txt}`;
    toast('Word 본문을 불러왔습니다.');
  }

  function loadSourceFromExcel() {
    if (typeof excelSheets === 'undefined' || !excelSheets.length) { toast('Excel 시트가 없습니다.'); return; }
    const sh = excelSheets[typeof activeSheetIdx !== 'undefined' ? activeSheetIdx : 0] || excelSheets[0];
    const lines = [];
    for (let r = 0; r < Math.min(sh.rows || 30, 30); r++) {
      const row = [];
      let any = false;
      for (let c = 0; c < Math.min(sh.cols || 10, 10); c++) {
        const val = typeof formatDisplayValue === 'function' ? formatDisplayValue(sh, r, c) : (sh.cells[`${r},${c}`]?.raw || '');
        if (val) any = true;
        row.push(val);
      }
      if (any) lines.push(row.join(' | '));
    }
    const ta = document.getElementById('hsAiPrompt');
    if (ta) ta.value = `아래 Excel 표(${sh.name}) 데이터를 분석해 KPI·차트·비교표 슬라이드로 구성해 주세요:\n\n${lines.join('\n')}`;
    toast(`Excel '${sh.name}' 표 데이터를 불러왔습니다.`);
  }

  function convertFromWord() {
    openAiModal();
    loadSourceFromWord();
  }

  function convertFromExcel() {
    openAiModal();
    loadSourceFromExcel();
  }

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
        method: 'POST',
        body: JSON.stringify({ prompt, slide_count: count, theme, engine: state.aiEngine }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.detail || `HTTP ${res.status}`);
      pushUndo();
      state.deck = {
        title: data.title || 'AI 프레젠테이션',
        theme: data.theme || theme,
        footer: data.title || 'NewtOffice HTML Slides',
        showNumbers: true,
        slides: data.slides,
      };
      state.currentIdx = 0;
      const ti = document.getElementById('docTitleInput');
      if (ti) ti.value = state.deck.title;
      saveState();
      closeModals();
      renderAll();
      toast(`AI 슬라이드 ${data.slides.length}장 생성 완료!`);
    } catch (err) {
      if (status) status.textContent = `생성 실패: ${err.message}`;
    } finally {
      if (btn) btn.disabled = false;
    }
  }

  /* ==================== FULLSCREEN PRESENTER ==================== */
  function startPresentation(fromStart = false) {
    if (!state.initialized) init();
    ensureModals();
    state.presIdx = fromStart ? 0 : state.currentIdx;
    state.presStartTs = Date.now();
    clearInterval(state.presTimerId);
    state.presTimerId = setInterval(() => {
      const el = document.getElementById('hsPresTimer');
      if (!el) return;
      const sec = Math.floor((Date.now() - state.presStartTs) / 1000);
      el.textContent = `${String(Math.floor(sec / 60)).padStart(2, '0')}:${String(sec % 60).padStart(2, '0')}`;
    }, 1000);
    const pres = document.getElementById('hsPresenter');
    pres?.classList.add('open');
    pres?.requestFullscreen?.().catch(() => {});
    renderPresenterSlide();
  }

  function closePresentation() {
    clearInterval(state.presTimerId);
    state.presTimerId = null;
    state.presLaser = false;
    const pres = document.getElementById('hsPresenter');
    pres?.classList.remove('open', 'laser-on');
    document.getElementById('hsPresOverview')?.classList.remove('open');
    if (document.fullscreenElement) document.exitFullscreen?.().catch(() => {});
  }

  function stepPres(delta) {
    const next = state.presIdx + delta;
    if (next < 0 || next >= state.deck.slides.length) return;
    state.presIdx = next;
    renderPresenterSlide();
  }

  function renderPresenterSlide() {
    const stage = document.getElementById('hsPresStage');
    const sl = state.deck.slides[state.presIdx];
    if (!stage || !sl) return;
    stage.innerHTML = R().renderSlideHtml(sl, state.deck, state.presIdx, state.deck.slides.length, false);
    const slideEl = stage.querySelector('.ns-slide');
    const scale = Math.min(window.innerWidth / 1280, window.innerHeight / 720);
    if (slideEl) slideEl.style.transform = `scale(${scale})`;
    const total = state.deck.slides.length;
    document.getElementById('hsPresCounter').textContent = `${state.presIdx + 1} / ${total}`;
    document.getElementById('hsPresProgress').style.width = `${((state.presIdx + 1) / total) * 100}%`;
    document.getElementById('hsPresNotes').textContent = `노트: ${sl.notes || '발표자 노트가 없습니다.'}`;
  }

  function togglePresNotes() {
    state.presNotesOpen = !state.presNotesOpen;
    document.getElementById('hsPresNotes')?.classList.toggle('open', state.presNotesOpen);
  }

  function togglePresLaser() {
    state.presLaser = !state.presLaser;
    document.getElementById('hsPresenter')?.classList.toggle('laser-on', state.presLaser);
  }

  function togglePresOverview() {
    const ov = document.getElementById('hsPresOverview');
    if (!ov) return;
    ov.classList.toggle('open');
    if (!ov.classList.contains('open')) return;
    const grid = document.getElementById('hsPresOvGrid');
    grid.innerHTML = '';
    const total = state.deck.slides.length;
    state.deck.slides.forEach((s, i) => {
      const card = document.createElement('div');
      card.className = `hs-pres-ov-item${i === state.presIdx ? ' cur' : ''}`;
      card.innerHTML = R().renderSlideHtml(s, state.deck, i, total, false);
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
    init,
    onEnterMode,
    setExternalZoom,
    undo,
    redo,
    openLayoutPicker,
    openTemplateModal,
    openAiModal,
    closeModals,
    addSlide,
    convertSlideType,
    moveSlide,
    duplicateSlide,
    deleteSlide,
    setTheme,
    toggleCurrentVariant,
    setDeckFooter,
    setShowNumbers,
    setNotes,
    updateSlideField,
    updateChartCsv,
    modTable,
    modList,
    applyTemplate,
    createNewDeck,
    getStandaloneHtml,
    exportHtml,
    importHtmlString,
    setAiEngine,
    loadSourceFromWord,
    loadSourceFromExcel,
    convertFromWord,
    convertFromExcel,
    runAiGenerate,
    startPresentation,
    closePresentation,
    stepPres,
    togglePresNotes,
    togglePresLaser,
    togglePresOverview,
    _setPickerCat,
    _pickLayout,
    _getState: () => ({
      title: state.deck?.title || '',
      theme: state.deck?.theme || 'navy',
      slideCount: state.deck?.slides?.length || 0,
      currentIdx: state.currentIdx,
      currentType: currentSlide()?.type || '',
    }),
  };
})(typeof window !== 'undefined' ? window : globalThis);
