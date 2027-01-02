/* NewtOffice Modular HTML Presentation Studio — Pure Slide Renderer & Standalone Exporter (v28)
 * Generates identical 16:9 HTML slides inside the live editor AND offline single-file .html exports.
 * Supports user-configurable mouse-hover annotation tooltips & draggable ⓘ annotation pins.
 */
(function (root) {
  'use strict';

  const DEFAULT_DESIGN_SYSTEM = {
    surface: 'clean',   // 'clean' | 'elevated' | 'glass' | 'executive'
    typo: 'modern',     // 'modern' | 'editorial' | 'classic' | 'bold'
    meshBg: false,
  };

  function getDesignSystem(deck) {
    return Object.assign({}, DEFAULT_DESIGN_SYSTEM, (deck && deck.designSystem) || {});
  }

  const DEFAULT_TOOLTIP_CONFIG = {
    enabled: true,
    showBadge: true,
    style: 'dark',       // 'dark' | 'light' | 'accent'
    position: 'auto',    // 'auto' | 'top' | 'bottom'
    maxWidth: 320,
    editorPreview: true,
  };

  function getTooltipConfig(deck) {
    return Object.assign({}, DEFAULT_TOOLTIP_CONFIG, (deck && deck.tooltipConfig) || {});
  }

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function normalizeTip(tip) {
    if (!tip) return null;
    if (typeof tip === 'string') {
      const b = tip.trim();
      return b ? { title: '', body: b } : null;
    }
    const title = String(tip.title || '').trim();
    const body = String(tip.body || '').trim();
    return (title || body) ? { title, body } : null;
  }

  function tooltipAttrs(tip) {
    const n = normalizeTip(tip);
    if (!n) return '';
    return ` data-has-tip="1" data-tip-title="${esc(n.title)}" data-tip-body="${esc(n.body)}"`;
  }

  function themeVarsStyle(theme) {
    return `--ns-bg:${theme.bg};--ns-surface:${theme.surface};--ns-primary:${theme.primary};--ns-accent:${theme.accent};--ns-accent-soft:${theme.accentSoft};--ns-text:${theme.text};--ns-muted:${theme.muted};--ns-border:${theme.border};--ns-inv-bg:${theme.invBg};--ns-inv-surface:${theme.invSurface};--ns-inv-text:${theme.invText};--ns-inv-muted:${theme.invMuted};`;
  }

  let _curRenderSlide = null;

  function buildElStyleCss(st, isBox = false, elId = '') {
    if (!st || typeof st !== 'object') return '';
    const parts = [];
    if (st.hidden === true) return 'display:none!important';
    if (st.fontFamily) parts.push(`font-family:${st.fontFamily}`);
    if (typeof st.fontSize === 'number' && st.fontSize > 0) parts.push(`font-size:${st.fontSize}px`);
    if (st.color) parts.push(`color:${st.color}`);
    if (st.bg) {
      parts.push(`background:${st.bg}`);
      if (!isBox && st.bg !== 'transparent') parts.push('border-radius:6px;padding:2px 6px');
      if (isBox && String(elId).startsWith('__tlDot_')) parts.push(`box-shadow:0 0 0 2px ${st.bg}`);
    }
    if (typeof st.borderWidth === 'number' && st.borderWidth > 0) {
      parts.push(`border:${st.borderWidth}px solid ${st.borderColor || '#4f46e5'}`);
    } else if (st.borderColor) {
      parts.push(`border-color:${st.borderColor}`);
    }
    if (typeof st.borderRadius === 'number') parts.push(`border-radius:${st.borderRadius}px`);
    if (typeof st.opacity === 'number') parts.push(`opacity:${st.opacity}`);
    if (typeof st.heightPx === 'number' && st.heightPx > 0) parts.push(`height:${st.heightPx}px`);
    if (typeof st.sizePx === 'number' && st.sizePx > 0) parts.push(`width:${st.sizePx}px;height:${st.sizePx}px`);
    if (st.bold === true) parts.push('font-weight:800');
    else if (st.bold === false) parts.push('font-weight:400');
    if (st.italic === true) parts.push('font-style:italic');
    else if (st.italic === false) parts.push('font-style:normal');
    const decos = [];
    if (st.underline) decos.push('underline');
    if (st.strike) decos.push('line-through');
    if (decos.length) parts.push(`text-decoration:${decos.join(' ')}`);
    if (st.align) parts.push(`text-align:${st.align}`);
    const dx = Number(st.dx) || 0;
    const dy = Number(st.dy) || 0;
    const sc = (typeof st.scale === 'number' && st.scale > 0 && st.scale !== 1) ? st.scale : 1;
    if (dx || dy || sc !== 1) {
      const tr = [];
      if (dx || dy) tr.push(`translate(${dx}px,${dy}px)`);
      if (sc !== 1) tr.push(`scale(${sc})`);
      parts.push(`transform:${tr.join(' ')}`);
    }
    return parts.join(';');
  }

  function bindAttr(path, editable) {
    const st = _curRenderSlide?.elStyles?.[path];
    const stCss = st ? buildElStyleCss(st, false, path) : '';
    const stylePart = stCss ? ` style="${esc(stCss)}"` : '';
    const tipPart = tooltipAttrs(st?.tooltip);
    return editable ? ` contenteditable="true" spellcheck="false" data-bind="${esc(path)}"${stylePart}${tipPart}` : `${stylePart}${tipPart}`;
  }

  function boxAttr(elId, editable, extraInlineCss = '') {
    const st = _curRenderSlide?.elStyles?.[elId];
    const stCss = st ? buildElStyleCss(st, true, elId) : '';
    const merged = [extraInlineCss, stCss].filter(Boolean).join(';');
    const stylePart = merged ? ` style="${esc(merged)}"` : '';
    const tipPart = tooltipAttrs(st?.tooltip);
    return editable ? ` data-box-el="${esc(elId)}"${stylePart}${tipPart}` : `${stylePart}${tipPart}`;
  }

  function freeArrowSvg(item) {
    const fill = item.bg && item.bg !== 'transparent' ? item.bg : '#4f46e5';
    const stroke = item.borderWidth && item.borderColor ? item.borderColor : 'none';
    const sw = item.borderWidth || 0;
    return `<svg viewBox="0 0 100 60" preserveAspectRatio="none" class="ns-free-arrow-svg"><polygon points="0,18 65,18 65,4 100,30 65,56 65,42 0,42" fill="${esc(fill)}" stroke="${esc(stroke)}" stroke-width="${sw}"/></svg>`;
  }

  function renderVectorShapeSvg(it, theme) {
    const C = root.NewtHtmlSlidesCatalog;
    const pts = Array.isArray(it.points) && it.points.length ? it.points : (C ? C.SHAPE_PRESETS[0].points : []);
    const w = Math.max(20, Math.round(it.w || 220));
    const h = Math.max(20, Math.round(it.h || 120));
    const isClosed = it.closed !== false;
    const isSmooth = Boolean(it.smooth);
    const sw = isClosed ? (Number(it.borderWidth) || 0) : Math.max(3, Number(it.borderWidth) || 4);
    const pad = Math.max(8, sw + (it.arrowStart || it.arrowEnd ? 14 : 4));
    const d = C ? C.buildShapePathD(pts, w, h, isClosed, isSmooth) : '';
    const fill = isClosed ? (it.bg || theme.primary || '#2563eb') : 'none';
    const stroke = isClosed
      ? (sw > 0 ? (it.borderColor || '#1e3a5f') : 'none')
      : (it.borderColor || it.bg || theme.accent || '#2563eb');
    const dashAttr = it.strokeDash ? ` stroke-dasharray="${esc(it.strokeDash)}"` : '';
    let heads = '';
    if (!isClosed && C && pts.length >= 2) {
      const pxPts = pts.map((p) => ({ x: ((Number(p.x) || 0) * w) / 100, y: ((Number(p.y) || 0) * h) / 100 }));
      const headSize = Math.max(12, Math.min(26, sw * 3.1));
      if (it.arrowEnd) heads += C.buildArrowHeadSvg(pxPts[pxPts.length - 2], pxPts[pxPts.length - 1], stroke, headSize);
      if (it.arrowStart) heads += C.buildArrowHeadSvg(pxPts[1], pxPts[0], stroke, headSize);
    }
    return `<svg class="ns-free-shape-svg" viewBox="${-pad} ${-pad} ${w + pad * 2} ${h + pad * 2}" overflow="visible" aria-hidden="true"><path d="${d}" fill="${esc(fill)}" stroke="${esc(stroke)}" stroke-width="${sw}" stroke-linejoin="round" stroke-linecap="round"${dashAttr}/>${heads}</svg>`;
  }

  function renderPointEditOverlay(it, activeVertexIdx) {
    const pts = Array.isArray(it.points) ? it.points : [];
    const isClosed = it.closed !== false;
    const n = pts.length;
    const segCount = isClosed ? n : Math.max(0, n - 1);
    const vertices = pts.map((p, i) => {
      const cls = `ns-pt-vertex${(p.curve || it.smooth) ? ' curved' : ''}${activeVertexIdx === i ? ' active' : ''}`;
      return `<div class="${cls}" data-pt-idx="${i}" style="left:${Number(p.x) || 0}%;top:${Number(p.y) || 0}%;" title="드래그: 이동 · 더블클릭: 곡선/각짐 · 우클릭: 삭제"></div>`;
    }).join('');
    const mids = [];
    for (let i = 0; i < segCount; i++) {
      const a = pts[i];
      const b = pts[(i + 1) % n];
      const mx = (((Number(a.x) || 0) + (Number(b.x) || 0)) / 2).toFixed(2);
      const my = (((Number(a.y) || 0) + (Number(b.y) || 0)) / 2).toFixed(2);
      mids.push(`<div class="ns-pt-mid" data-edge-idx="${i}" style="left:${mx}%;top:${my}%;" title="클릭/드래그하여 꼭짓점 추가">+</div>`);
    }
    return `<div class="ns-pt-overlay">${mids.join('')}${vertices}</div>`;
  }

  function renderFreeItemsHtml(slide, theme, editable, selectedFreeId, pointEditState = null) {
    const items = Array.isArray(slide.freeItems) ? slide.freeItems : [];
    if (!items.length) return '';
    const C = root.NewtHtmlSlidesCatalog;
    const handlesHtml = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']
      .map((d) => `<div class="ns-rh" data-dir="${d}"></div>`)
      .join('') + '<div class="ns-rot-handle" title="드래그하여 회전"></div>';

    const inner = items.map((it, idx) => {
      const isSel = editable && it.id === selectedFreeId;
      const isPointEdit = isSel && it.type === 'shape' && pointEditState && pointEditState.itemId === it.id;
      const isVector = it.type === 'line' || it.type === 'arrow' || it.type === 'shape';
      const decos = [];
      if (it.underline) decos.push('underline');
      if (it.strike) decos.push('line-through');
      const baseStyle = [
        `left:${Math.round(it.x || 0)}px`,
        `top:${Math.round(it.y || 0)}px`,
        `width:${Math.round(it.w || 220)}px`,
        `height:${Math.round(it.h || 80)}px`,
        `z-index:${20 + idx}`,
        `opacity:${typeof it.opacity === 'number' ? it.opacity : 1}`,
        it.rotate ? `transform:rotate(${it.rotate}deg)` : '',
        !isVector ? `background:${it.bg || 'transparent'}` : 'background:transparent',
        `color:${it.color || (slide.variant === 'inverted' ? theme.invText : theme.text)}`,
        `font-family:${it.fontFamily || "'Pretendard','Malgun Gothic',sans-serif"}`,
        `font-size:${it.fontSize || 20}px`,
        `font-weight:${it.bold ? '800' : '400'}`,
        `font-style:${it.italic ? 'italic' : 'normal'}`,
        decos.length ? `text-decoration:${decos.join(' ')}` : '',
        `text-align:${it.align || 'left'}`,
        (!isVector && it.borderWidth && it.borderWidth > 0) ? `border:${it.borderWidth}px solid ${it.borderColor || '#64748b'}` : '',
        it.type === 'circle' || it.type === 'pin' ? 'border-radius:50%' : (it.type === 'shape' ? '' : (typeof it.borderRadius === 'number' ? `border-radius:${it.borderRadius}px` : '')),
      ].filter(Boolean).join(';');

      const vJustify = it.valign === 'middle' ? 'center' : (it.valign === 'bottom' ? 'flex-end' : 'flex-start');
      let body = '';
      if (it.type === 'pin') {
        body = `<div class="ns-free-text"${editable ? ` contenteditable="true" spellcheck="false" data-free-text="${esc(it.id)}"` : ''} style="justify-content:center;padding:0;line-height:1;">${esc(it.text || 'i')}</div>`;
      } else if (it.type === 'shape') {
        const showTxt = it.closed !== false || (it.text && String(it.text).trim());
        body = `${renderVectorShapeSvg(it, theme)}${showTxt ? `<div class="ns-free-text"${editable && !isPointEdit ? ` contenteditable="true" spellcheck="false" data-free-text="${esc(it.id)}"` : ''} style="position:relative;z-index:2;justify-content:${vJustify};text-align:${esc(it.align || 'center')};">${esc(it.text || '')}</div>` : ''}`;
      } else if (it.type === 'arrow') {
        body = `${freeArrowSvg(it)}<div class="ns-free-text"${editable ? ` contenteditable="true" spellcheck="false" data-free-text="${esc(it.id)}"` : ''} style="position:relative;z-index:2;justify-content:center;text-align:${esc(it.align || 'center')};">${esc(it.text || '')}</div>`;
      } else if (it.type === 'line') {
        body = `<div class="ns-free-line-bar" style="height:${Math.max(2, it.borderWidth || 3)}px;background:${esc(it.borderColor || it.color || theme.accent || '#334155')};"></div>`;
      } else if (it.type === 'chart') {
        const fakeSlide = {
          chartType: it.chartType || 'bar',
          labels: it.labels || ['1Q', '2Q', '3Q', '4Q'],
          values: it.values || [30, 55, 42, 78],
          unit: it.unit || '',
          highlightIdx: typeof it.highlightIdx === 'number' ? it.highlightIdx : -1,
          variant: slide.variant,
        };
        const svg = C ? C.renderChartSvg(fakeSlide, theme) : '';
        body = `<div class="ns-free-chart-wrap"><div class="ns-free-chart-title"${editable ? ` contenteditable="true" spellcheck="false" data-free-chart-title="${esc(it.id)}"` : ''}>${esc(it.chartTitle || '그래프')}</div><div class="ns-free-chart-svg">${svg}</div></div>`;
      } else if (it.type === 'table') {
        const headers = Array.isArray(it.headers) ? it.headers : ['구분', '항목 A', '항목 B'];
        const rows = Array.isArray(it.rows) ? it.rows : [];
        const hlCol = typeof it.highlightCol === 'number' ? it.highlightCol : -1;
        const hBg = it.headerBg || theme.primary || '#1e3a5f';
        const hCol = C && C.contrastTextForBg ? C.contrastTextForBg(hBg) : '#ffffff';
        body = `<div class="ns-free-table-wrap"><table class="ns-free-table${it.striped === false ? '' : ' striped'}">
          <thead><tr>${headers.map((h, ci) => `<th style="background:${ci === hlCol ? (theme.accent || '#2563eb') : hBg};color:${ci === hlCol ? '#ffffff' : hCol};"${editable ? ` contenteditable="true" spellcheck="false" data-free-tbl-cell="${esc(it.id)}:h:${ci}"` : ''}>${esc(h)}</th>`).join('')}</tr></thead>
          <tbody>${rows.map((row, ri) => `<tr>${headers.map((_, ci) => `<td class="${ci === hlCol ? 'hl' : ''}"${editable ? ` contenteditable="true" spellcheck="false" data-free-tbl-cell="${esc(it.id)}:${ri}:${ci}"` : ''}>${esc(row[ci] ?? '')}</td>`).join('')}</tr>`).join('')}</tbody>
        </table></div>`;
      } else if (it.type === 'icon') {
        const svg = C && C.renderIconSvg ? C.renderIconSvg(it.iconId || 'rocket', it.color || theme.accent || '#2563eb') : '';
        body = `<div class="ns-free-icon-wrap">${svg}</div>`;
      } else if (it.type === 'kpiBadge') {
        const ac = it.accentColor || theme.accent || '#2563eb';
        const pct = Math.max(0, Math.min(100, Number(it.percent ?? 80)));
        if (it.widgetStyle === 'trend') {
          const isNeg = String(it.delta || '').includes('-') || String(it.delta || '').includes('▼');
          body = `<div class="ns-free-kpi trend">
            <div class="ns-fkpi-lbl">${esc(it.label || '핵심 지표')}</div>
            <div class="ns-fkpi-row">
              <strong class="ns-fkpi-val" style="color:${esc(theme.primary || it.color || '#0f172a')};">${esc(it.value || '86%')}</strong>
              <span class="ns-fkpi-delta${isNeg ? ' neg' : ''}">${esc(it.delta || '▲ +14.2%')}</span>
            </div>
          </div>`;
        } else {
          body = `<div class="ns-free-kpi progress">
            <div class="ns-fkpi-row" style="margin-bottom:8px;">
              <span class="ns-fkpi-lbl">${esc(it.label || '목표 달성률')}</span>
              <strong class="ns-fkpi-pct" style="color:${esc(ac)};">${pct}%</strong>
            </div>
            <div class="ns-kpi-prog-track"><div class="ns-kpi-prog-fill" style="width:${pct}%;background:${esc(ac)};"></div></div>
          </div>`;
        }
      } else if (it.type === 'image') {
        body = it.imageUrl
          ? `<img src="${esc(it.imageUrl)}" alt="이미지" style="width:100%;height:100%;object-fit:${esc(it.fit || 'contain')};display:block;pointer-events:none;"/>`
          : `<div class="ns-img-placeholder" style="width:100%;height:100%;justify-content:center;">이미지 없음</div>`;
      } else {
        body = `<div class="ns-free-text"${editable ? ` contenteditable="true" spellcheck="false" data-free-text="${esc(it.id)}"` : ''} style="justify-content:${vJustify};">${esc(it.text || '')}</div>`;
      }

      const tipPart = tooltipAttrs(it.tooltip);
      const overlay = isPointEdit ? renderPointEditOverlay(it, pointEditState.activeVertexIdx) : (isSel ? handlesHtml : '');
      return `<div class="ns-free-item ns-free-${esc(it.type)}${isSel ? ' selected' : ''}${isPointEdit ? ' point-edit' : ''}" data-free-id="${esc(it.id)}" style="${esc(baseStyle)}"${tipPart}>${body}${overlay}</div>`;
    }).join('');

    return `<div class="ns-free-layer">${inner}</div>`;
  }

  function headerHtml(slide, editable) {
    return `
      <div class="ns-header">
        ${slide.kicker !== undefined ? `<div class="ns-kicker"${bindAttr('kicker', editable)}>${esc(slide.kicker || '')}</div>` : ''}
        <h1 class="ns-title"${bindAttr('title', editable)}>${esc(slide.title || '슬라이드 제목')}</h1>
        ${slide.subtitle !== undefined ? `<p class="ns-subtitle"${bindAttr('subtitle', editable)}>${esc(slide.subtitle || '')}</p>` : ''}
      </div>
    `;
  }

  function renderSlideInner(slide, theme, editable) {
    const C = root.NewtHtmlSlidesCatalog;
    const t = slide.type || 'three_col';

    if (t === 'cover') {
      return `
        <div class="ns-cover-decor"></div>
        <div class="ns-cover-body">
          <span class="ns-pill-badge"${bindAttr('badge', editable)}>${esc(slide.badge || 'PRESENTATION')}</span>
          <h1 class="ns-cover-title"${bindAttr('title', editable)}>${esc(slide.title || '프레젠테이션 제목')}</h1>
          <p class="ns-cover-subtitle"${bindAttr('subtitle', editable)}>${esc(slide.subtitle || '')}</p>
          <div class="ns-cover-rule"${boxAttr('__coverRule', editable)}></div>
          <div class="ns-cover-meta"${bindAttr('meta', editable)}>${esc(slide.meta || '')}</div>
        </div>
      `;
    }

    if (t === 'section') {
      return `
        <div class="ns-section-body">
          <div class="ns-section-num"${bindAttr('num', editable)}>${esc(slide.num || '01')}</div>
          <h1 class="ns-section-title"${bindAttr('title', editable)}>${esc(slide.title || '섹션 제목')}</h1>
          <div class="ns-cover-rule"${boxAttr('__coverRule', editable)}></div>
          <p class="ns-section-sub"${bindAttr('subtitle', editable)}>${esc(slide.subtitle || '')}</p>
        </div>
      `;
    }

    if (t === 'closing') {
      const actions = Array.isArray(slide.actions) ? slide.actions : [];
      return `
        <div class="ns-cover-decor"></div>
        <div class="ns-closing-body">
          <span class="ns-pill-badge"${bindAttr('badge', editable)}>${esc(slide.badge || 'THANK YOU')}</span>
          <h1 class="ns-cover-title"${bindAttr('title', editable)}>${esc(slide.title || '경청해 주셔서 감사합니다')}</h1>
          <p class="ns-cover-subtitle"${bindAttr('subtitle', editable)}>${esc(slide.subtitle || '')}</p>
          ${actions.length ? `<div class="ns-closing-actions">${actions.map((a, i) => `<div class="ns-closing-chip"${bindAttr(`actions.${i}`, editable)}>${esc(a)}</div>`).join('')}</div>` : ''}
          <div class="ns-cover-meta"${bindAttr('contact', editable)}>${esc(slide.contact || '')}</div>
        </div>
      `;
    }

    if (t === 'agenda') {
      const items = Array.isArray(slide.items) ? slide.items : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-agenda-grid">
          ${items.map((it, i) => `
            <div class="ns-agenda-card">
              <div class="ns-num-badge"${bindAttr(`items.${i}.num`, editable)}>${esc(it.num || String(i + 1).padStart(2, '0'))}</div>
              <div class="ns-agenda-text">
                <div class="ns-card-title"${bindAttr(`items.${i}.title`, editable)}>${esc(it.title || '')}</div>
                <div class="ns-card-body"${bindAttr(`items.${i}.desc`, editable)}>${esc(it.desc || '')}</div>
              </div>
            </div>
          `).join('')}
        </div>`;
    }

    if (t === 'exec_summary') {
      const pts = Array.isArray(slide.points) ? slide.points : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-exec-headline"${bindAttr('headline', editable)}>${esc(slide.headline || '')}</div>
        <div class="ns-grid-3">
          ${pts.map((pt, i) => `
            <div class="ns-card ns-card-accent-top">
              <div class="ns-card-kicker"${bindAttr(`points.${i}.label`, editable)}>${esc(pt.label || `포인트 ${i + 1}`)}</div>
              <div class="ns-card-title"${bindAttr(`points.${i}.title`, editable)}>${esc(pt.title || '')}</div>
              <div class="ns-card-body"${bindAttr(`points.${i}.body`, editable)}>${esc(pt.body || '')}</div>
            </div>
          `).join('')}
        </div>`;
    }

    if (t === 'kpi') {
      const metrics = Array.isArray(slide.metrics) ? slide.metrics : [];
      const cols = Math.min(4, Math.max(2, metrics.length));
      return `${headerHtml(slide, editable)}
        <div class="ns-kpi-grid" style="grid-template-columns:repeat(${cols},minmax(0,1fr));">
          ${metrics.map((m, i) => {
            const tr = m.trend === 'down' ? 'down' : (m.trend === 'flat' ? 'flat' : 'up');
            return `<div class="ns-kpi-card">
              <div class="ns-kpi-label"${bindAttr(`metrics.${i}.label`, editable)}>${esc(m.label || '')}</div>
              <div class="ns-kpi-value"${bindAttr(`metrics.${i}.value`, editable)}>${esc(m.value || '0')}</div>
              <div class="ns-kpi-delta ${tr}"${bindAttr(`metrics.${i}.delta`, editable)}>${esc(m.delta || '')}</div>
              <div class="ns-kpi-note"${bindAttr(`metrics.${i}.note`, editable)}>${esc(m.note || '')}</div>
            </div>`;
          }).join('')}
        </div>
        ${slide.insight !== undefined ? `<div class="ns-insight-bar"${bindAttr('insight', editable)}>${esc(slide.insight || '')}</div>` : ''}`;
    }

    if (t === 'chart') {
      const insights = Array.isArray(slide.insights) ? slide.insights : [];
      const svg = C ? C.renderChartSvg(slide, theme) : '';
      return `${headerHtml(slide, editable)}
        <div class="ns-chart-split">
          <div class="ns-chart-box"${boxAttr('__chartBox', editable)}>
            <div class="ns-chart-title"${bindAttr('chartTitle', editable)}>${esc(slide.chartTitle || '차트')}</div>
            <div class="ns-chart-canvas">${svg}</div>
          </div>
          <div class="ns-chart-insights">
            ${insights.map((ins, i) => `
              <div class="ns-insight-card"${boxAttr(`__card_${i}`, editable)}>
                <div class="ns-card-title"${bindAttr(`insights.${i}.title`, editable)}>${esc(ins.title || '')}</div>
                <div class="ns-card-body"${bindAttr(`insights.${i}.body`, editable)}>${esc(ins.body || '')}</div>
              </div>
            `).join('')}
          </div>
        </div>`;
    }

    if (t === 'table') {
      const headers = Array.isArray(slide.headers) ? slide.headers : [];
      const rows = Array.isArray(slide.rows) ? slide.rows : [];
      const hc = typeof slide.highlightCol === 'number' ? slide.highlightCol : -1;
      return `${headerHtml(slide, editable)}
        <div class="ns-table-wrap"${boxAttr('__tableWrap', editable)}>
          <table class="ns-table">
            <thead>
              <tr>${headers.map((h, ci) => `<th class="${ci === hc ? 'ns-hl-col' : ''}"${bindAttr(`headers.${ci}`, editable)}>${esc(h)}</th>`).join('')}</tr>
            </thead>
            <tbody>
              ${rows.map((r, ri) => `<tr>${(r || []).map((cell, ci) => `<td class="${ci === hc ? 'ns-hl-col' : ''} ${ci === 0 ? 'ns-first-col' : ''}"${bindAttr(`rows.${ri}.${ci}`, editable)}>${esc(cell)}</td>`).join('')}</tr>`).join('')}
            </tbody>
          </table>
        </div>
        ${slide.footnote !== undefined ? `<div class="ns-footnote"${bindAttr('footnote', editable)}>${esc(slide.footnote || '')}</div>` : ''}`;
    }

    if (t === 'two_col') {
      const left = Array.isArray(slide.leftItems) ? slide.leftItems : [];
      const right = Array.isArray(slide.rightItems) ? slide.rightItems : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-two-col">
          <div class="ns-comp-card">
            <span class="ns-comp-tag muted"${bindAttr('leftTag', editable)}>${esc(slide.leftTag || 'AS-IS')}</span>
            <h3 class="ns-comp-title"${bindAttr('leftTitle', editable)}>${esc(slide.leftTitle || '')}</h3>
            <ul class="ns-bullet-list">${left.map((it, i) => `<li${bindAttr(`leftItems.${i}`, editable)}>${esc(it)}</li>`).join('')}</ul>
          </div>
          <div class="ns-comp-card accent">
            <span class="ns-comp-tag accent"${bindAttr('rightTag', editable)}>${esc(slide.rightTag || 'TO-BE')}</span>
            <h3 class="ns-comp-title"${bindAttr('rightTitle', editable)}>${esc(slide.rightTitle || '')}</h3>
            <ul class="ns-bullet-list">${right.map((it, i) => `<li${bindAttr(`rightItems.${i}`, editable)}>${esc(it)}</li>`).join('')}</ul>
          </div>
        </div>
        ${slide.takeaway !== undefined ? `<div class="ns-insight-bar"${bindAttr('takeaway', editable)}>${esc(slide.takeaway || '')}</div>` : ''}`;
    }

    if (t === 'three_col') {
      const cards = Array.isArray(slide.cards) ? slide.cards : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-grid-3">
          ${cards.map((c, i) => `
            <div class="ns-card ns-pillar-card">
              <div class="ns-num-badge"${bindAttr(`cards.${i}.badge`, editable)}>${esc(c.badge || String(i + 1).padStart(2, '0'))}</div>
              <div class="ns-card-title lg"${bindAttr(`cards.${i}.title`, editable)}>${esc(c.title || '')}</div>
              <div class="ns-card-body"${bindAttr(`cards.${i}.body`, editable)}>${esc(c.body || '')}</div>
              ${c.highlight !== undefined ? `<div class="ns-pillar-hl"${bindAttr(`cards.${i}.highlight`, editable)}>${esc(c.highlight || '')}</div>` : ''}
            </div>
          `).join('')}
        </div>`;
    }

    if (t === 'swot') {
      const quads = Array.isArray(slide.quadrants) ? slide.quadrants : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-swot-grid">
          ${quads.map((q, qi) => `
            <div class="ns-swot-card" style="--sw-col:${esc(q.color || theme.primary)};">
              <div class="ns-swot-head">
                <span class="ns-swot-key"${bindAttr(`quadrants.${qi}.key`, editable)}>${esc(q.key || '')}</span>
                <span class="ns-swot-title"${bindAttr(`quadrants.${qi}.title`, editable)}>${esc(q.title || '')}</span>
              </div>
              <ul class="ns-bullet-list compact">${(q.items || []).map((it, ii) => `<li${bindAttr(`quadrants.${qi}.items.${ii}`, editable)}>${esc(it)}</li>`).join('')}</ul>
            </div>
          `).join('')}
        </div>`;
    }

    if (t === 'quote') {
      const stats = Array.isArray(slide.stats) ? slide.stats : [];
      return `
        <div class="ns-quote-body">
          <div class="ns-kicker"${bindAttr('kicker', editable)}>${esc(slide.kicker || 'KEY MESSAGE')}</div>
          <blockquote class="ns-quote-text"${bindAttr('quote', editable)}>${esc(slide.quote || '')}</blockquote>
          <div class="ns-quote-attr">
            <strong${bindAttr('author', editable)}>${esc(slide.author || '')}</strong>
            <span${bindAttr('role', editable)}>${esc(slide.role || '')}</span>
          </div>
          ${stats.length ? `<div class="ns-quote-stats">${stats.map((s, i) => `
            <div class="ns-quote-stat">
              <div class="ns-qs-val"${bindAttr(`stats.${i}.value`, editable)}>${esc(s.value || '')}</div>
              <div class="ns-qs-lbl"${bindAttr(`stats.${i}.label`, editable)}>${esc(s.label || '')}</div>
            </div>`).join('')}</div>` : ''}
        </div>`;
    }

    if (t === 'process') {
      const steps = Array.isArray(slide.steps) ? slide.steps : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-process-row">
          ${steps.map((st, i) => `
            <div class="ns-process-step"${boxAttr(`__card_${i}`, editable)}>
              <div class="ns-num-badge"${bindAttr(`steps.${i}.num`, editable)}>${esc(st.num || String(i + 1).padStart(2, '0'))}</div>
              <div class="ns-card-title"${bindAttr(`steps.${i}.title`, editable)}>${esc(st.title || '')}</div>
              <div class="ns-card-body"${bindAttr(`steps.${i}.desc`, editable)}>${esc(st.desc || '')}</div>
            </div>
            ${i < steps.length - 1 ? `<div class="ns-process-arrow"${boxAttr(`__procArrow_${i}`, editable)} aria-hidden="true">→</div>` : ''}
          `).join('')}
        </div>`;
    }

    if (t === 'timeline') {
      const ms = Array.isArray(slide.milestones) ? slide.milestones : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-timeline-wrap">
          <div class="ns-timeline-grid" style="grid-template-columns:repeat(${Math.max(2, ms.length)},minmax(0,1fr));">
            <div class="ns-timeline-line"${boxAttr('__tlLine', editable)}></div>
            ${ms.map((m, i) => `
              <div class="ns-timeline-item">
                <div class="ns-tl-date"${bindAttr(`milestones.${i}.date`, editable)}>${esc(m.date || '')}</div>
                <div class="ns-tl-dot"${boxAttr(`__tlDot_${i}`, editable)}></div>
                <div class="ns-card ns-tl-card"${boxAttr(`__card_${i}`, editable)}>
                  <div class="ns-card-title"${bindAttr(`milestones.${i}.title`, editable)}>${esc(m.title || '')}</div>
                  <div class="ns-card-body"${bindAttr(`milestones.${i}.desc`, editable)}>${esc(m.desc || '')}</div>
                </div>
              </div>
            `).join('')}
          </div>
        </div>`;
    }

    if (t === 'checklist') {
      const tasks = Array.isArray(slide.tasks) ? slide.tasks : [];
      const stCls = (s) => (s === '완료' ? 'done' : (s === '진행중' ? 'prog' : 'todo'));
      return `${headerHtml(slide, editable)}
        <div class="ns-table-wrap"${boxAttr('__tableWrap', editable)}>
          <table class="ns-table ns-check-table">
            <thead>
              <tr><th style="width:52%;">실행 과제</th><th style="width:20%;">담당</th><th style="width:14%;">기한</th><th style="width:14%;">상태</th></tr>
            </thead>
            <tbody>
              ${tasks.map((tk, i) => `
                <tr>
                  <td class="ns-first-col"${bindAttr(`tasks.${i}.task`, editable)}>${esc(tk.task || '')}</td>
                  <td${bindAttr(`tasks.${i}.owner`, editable)}>${esc(tk.owner || '')}</td>
                  <td${bindAttr(`tasks.${i}.due`, editable)}>${esc(tk.due || '')}</td>
                  <td><button type="button" class="ns-status-pill ${stCls(tk.status)}" ${editable ? `data-toggle-task="${i}" title="클릭하여 상태 변경"` : 'tabindex="-1"'}>${esc(tk.status || '예정')}</button></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>`;
    }

    if (t === 'image_split') {
      const bullets = Array.isArray(slide.bullets) ? slide.bullets : [];
      const imgBlock = `
        <div class="ns-img-frame${editable ? ' editable' : ''}" ${editable ? 'data-upload-img="1"' : ''}>
          ${slide.imageUrl
            ? `<img src="${esc(slide.imageUrl)}" alt="슬라이드 이미지"/>`
            : `<div class="ns-img-placeholder">
                 <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="3" width="18" height="18" rx="3"/><circle cx="8.5" cy="8.5" r="1.5"/><path d="M21 15l-5-5L5 21"/></svg>
                 <span>${editable ? '클릭하거나 우측 패널에서 이미지 추가' : '시각 자료 영역'}</span>
               </div>`}
        </div>
        ${slide.caption !== undefined ? `<div class="ns-img-caption"${bindAttr('caption', editable)}>${esc(slide.caption || '')}</div>` : ''}
      `;
      const textBlock = `
        <div class="ns-split-text">
          ${headerHtml(slide, editable)}
          <ul class="ns-bullet-list lg">${bullets.map((b, i) => `<li${bindAttr(`bullets.${i}`, editable)}>${esc(b)}</li>`).join('')}</ul>
        </div>
      `;
      return `<div class="ns-img-split ${slide.side === 'left' ? 'left' : 'right'}">
        ${slide.side === 'left' ? `<div class="ns-split-media">${imgBlock}</div>${textBlock}` : `${textBlock}<div class="ns-split-media">${imgBlock}</div>`}
      </div>`;
    }

    /* ==================== 14 NEW STYLE-AGNOSTIC LAYOUT RENDERERS ==================== */
    if (t === 'blank') {
      return editable
        ? `<div class="ns-blank-hint">빈 캔버스 — 상단 리본에서 텍스트 상자, 도형, 그래프, 이미지를 자유롭게 추가해 배치하세요.</div>`
        : '';
    }

    if (t === 'title_body') {
      return `${headerHtml(slide, editable)}
        <div class="ns-card ns-title-body-card">
          <div class="ns-body-text"${bindAttr('body', editable)}>${esc(slide.body || '')}</div>
        </div>`;
    }

    if (t === 'two_col_text') {
      return `${headerHtml(slide, editable)}
        <div class="ns-two-col">
          <div class="ns-card ns-edit-col">
            <h3 class="ns-comp-title"${bindAttr('leftHeading', editable)}>${esc(slide.leftHeading || '')}</h3>
            <div class="ns-body-text"${bindAttr('leftBody', editable)}>${esc(slide.leftBody || '')}</div>
          </div>
          <div class="ns-card ns-edit-col">
            <h3 class="ns-comp-title"${bindAttr('rightHeading', editable)}>${esc(slide.rightHeading || '')}</h3>
            <div class="ns-body-text"${bindAttr('rightBody', editable)}>${esc(slide.rightBody || '')}</div>
          </div>
        </div>`;
    }

    if (t === 'big_number') {
      const subs = Array.isArray(slide.subStats) ? slide.subStats : [];
      return `
        <div class="ns-bignum-wrap">
          <div class="ns-bignum-main">
            <div class="ns-kicker"${bindAttr('kicker', editable)}>${esc(slide.kicker || 'KEY STAT')}</div>
            <div class="ns-bignum-val"${bindAttr('bigValue', editable)}>${esc(slide.bigValue || '98%')}</div>
            <div class="ns-bignum-lbl"${bindAttr('bigLabel', editable)}>${esc(slide.bigLabel || '')}</div>
            <p class="ns-bignum-head"${bindAttr('headline', editable)}>${esc(slide.headline || '')}</p>
          </div>
          <div class="ns-bignum-side">
            ${subs.map((ss, i) => `
              <div class="ns-card ns-bignum-subcard">
                <div class="ns-bignum-subval"${bindAttr(`subStats.${i}.value`, editable)}>${esc(ss.value || '')}</div>
                <div class="ns-card-body"${bindAttr(`subStats.${i}.label`, editable)}>${esc(ss.label || '')}</div>
              </div>
            `).join('')}
          </div>
        </div>`;
    }

    if (t === 'dual_chart') {
      const lc = slide.leftChart || { chartType: 'bar', chartTitle: '좌측 그래프', labels: ['1Q', '2Q', '3Q'], values: [30, 55, 70], unit: '' };
      const rc = slide.rightChart || { chartType: 'donut', chartTitle: '우측 그래프', labels: ['A', 'B', 'C'], values: [50, 30, 20], unit: '%' };
      const lSvg = C ? C.renderChartSvg({ ...lc, variant: slide.variant }, theme) : '';
      const rSvg = C ? C.renderChartSvg({ ...rc, variant: slide.variant }, theme) : '';
      return `${headerHtml(slide, editable)}
        <div class="ns-dual-chart-grid">
          <div class="ns-chart-box"${boxAttr('__chartLeft', editable)}>
            <div class="ns-chart-title"${bindAttr('leftChart.chartTitle', editable)}>${esc(lc.chartTitle || '좌측 그래프')}</div>
            <div class="ns-chart-canvas">${lSvg}</div>
          </div>
          <div class="ns-chart-box"${boxAttr('__chartRight', editable)}>
            <div class="ns-chart-title"${bindAttr('rightChart.chartTitle', editable)}>${esc(rc.chartTitle || '우측 그래프')}</div>
            <div class="ns-chart-canvas">${rSvg}</div>
          </div>
        </div>`;
    }

    if (t === 'funnel') {
      const stages = Array.isArray(slide.stages) ? slide.stages : [];
      const pal = theme.chartPalette || ['#1e3a5f', '#2563eb', '#0ea5e9', '#64748b'];
      return `${headerHtml(slide, editable)}
        <div class="ns-funnel-list">
          ${stages.map((st, i) => {
            const pct = Math.max(20, Math.min(100, Number(st.pct) || (100 - i * 20)));
            const col = pal[i % pal.length];
            return `<div class="ns-funnel-row">
              <div class="ns-funnel-bar"${boxAttr(`__funnelBar_${i}`, editable, `width:${pct}%;background:${esc(col)};`)}>
                <span class="ns-funnel-lbl"${bindAttr(`stages.${i}.label`, editable)}>${esc(st.label || '')}</span>
                <strong class="ns-funnel-val"${bindAttr(`stages.${i}.value`, editable)}>${esc(st.value || '')}</strong>
              </div>
              <div class="ns-funnel-note"${bindAttr(`stages.${i}.note`, editable)}>${esc(st.note || '')}</div>
            </div>`;
          }).join('')}
        </div>`;
    }

    if (t === 'bento') {
      const h = slide.heroCard || {};
      const sl = slide.smallLeft || {};
      const sr = slide.smallRight || {};
      const wd = slide.wideCard || {};
      return `${headerHtml(slide, editable)}
        <div class="ns-bento-grid">
          <div class="ns-bento-hero"${boxAttr('__bentoHero', editable)}>
            <span class="ns-pill-badge sm"${bindAttr('heroCard.badge', editable)}>${esc(h.badge || 'FOCUS')}</span>
            <div class="ns-bento-stat"${bindAttr('heroCard.stat', editable)}>${esc(h.stat || '')}</div>
            <div class="ns-bento-htitle"${bindAttr('heroCard.title', editable)}>${esc(h.title || '')}</div>
            <div class="ns-bento-hbody"${bindAttr('heroCard.body', editable)}>${esc(h.body || '')}</div>
          </div>
          <div class="ns-bento-right">
            <div class="ns-bento-small-row">
              <div class="ns-card ns-bento-sm">
                <div class="ns-kpi-value sm"${bindAttr('smallLeft.value', editable)}>${esc(sl.value || '')}</div>
                <div class="ns-card-body"${bindAttr('smallLeft.label', editable)}>${esc(sl.label || '')}</div>
              </div>
              <div class="ns-card ns-bento-sm">
                <div class="ns-kpi-value sm"${bindAttr('smallRight.value', editable)}>${esc(sr.value || '')}</div>
                <div class="ns-card-body"${bindAttr('smallRight.label', editable)}>${esc(sr.label || '')}</div>
              </div>
            </div>
            <div class="ns-card ns-bento-wide">
              <div class="ns-card-title lg"${bindAttr('wideCard.title', editable)}>${esc(wd.title || '')}</div>
              <div class="ns-card-body"${bindAttr('wideCard.body', editable)}>${esc(wd.body || '')}</div>
            </div>
          </div>
        </div>`;
    }

    if (t === 'four_col') {
      const cards = Array.isArray(slide.cards) ? slide.cards : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-grid-4">
          ${cards.map((c, i) => `
            <div class="ns-card ns-four-card">
              <div class="ns-num-badge"${bindAttr(`cards.${i}.badge`, editable)}>${esc(c.badge || String(i + 1).padStart(2, '0'))}</div>
              <div class="ns-card-title"${bindAttr(`cards.${i}.title`, editable)}>${esc(c.title || '')}</div>
              <div class="ns-card-body"${bindAttr(`cards.${i}.body`, editable)}>${esc(c.body || '')}</div>
            </div>
          `).join('')}
        </div>`;
    }

    if (t === 'pros_cons') {
      const pros = Array.isArray(slide.prosItems) ? slide.prosItems : [];
      const cons = Array.isArray(slide.consItems) ? slide.consItems : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-two-col">
          <div class="ns-comp-card ns-pros-card">
            <h3 class="ns-comp-title" style="color:#059669;"${bindAttr('prosTitle', editable)}>${esc(slide.prosTitle || 'PROS')}</h3>
            <ul class="ns-bullet-list">${pros.map((it, i) => `<li${bindAttr(`prosItems.${i}`, editable)}>${esc(it)}</li>`).join('')}</ul>
          </div>
          <div class="ns-comp-card ns-cons-card">
            <h3 class="ns-comp-title" style="color:#dc2626;"${bindAttr('consTitle', editable)}>${esc(slide.consTitle || 'CONS')}</h3>
            <ul class="ns-bullet-list">${cons.map((it, i) => `<li${bindAttr(`consItems.${i}`, editable)}>${esc(it)}</li>`).join('')}</ul>
          </div>
        </div>
        ${slide.verdict !== undefined ? `<div class="ns-insight-bar"${bindAttr('verdict', editable)}>${esc(slide.verdict || '')}</div>` : ''}`;
    }

    if (t === 'pricing') {
      const plans = Array.isArray(slide.plans) ? slide.plans : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-grid-3">
          ${plans.map((pl, i) => `
            <div class="ns-card ns-price-card${pl.recommended ? ' rec' : ''}">
              ${pl.badge ? `<span class="ns-price-badge"${bindAttr(`plans.${i}.badge`, editable)}>${esc(pl.badge)}</span>` : ''}
              <div class="ns-card-title"${bindAttr(`plans.${i}.name`, editable)}>${esc(pl.name || '')}</div>
              <div class="ns-price-val"${bindAttr(`plans.${i}.price`, editable)}>${esc(pl.price || '')}</div>
              <div class="ns-card-body" style="margin-bottom:8px;"${bindAttr(`plans.${i}.desc`, editable)}>${esc(pl.desc || '')}</div>
              <ul class="ns-bullet-list compact">${(pl.features || []).map((f, fi) => `<li${bindAttr(`plans.${i}.features.${fi}`, editable)}>${esc(f)}</li>`).join('')}</ul>
            </div>
          `).join('')}
        </div>`;
    }

    if (t === 'hero_image') {
      return `
        <div class="ns-hero-img-wrap">
          <div class="ns-img-frame ns-hero-frame${editable ? ' editable' : ''}" ${editable ? 'data-upload-img="1"' : ''}>
            ${slide.imageUrl
              ? `<img src="${esc(slide.imageUrl)}" alt="와이드 이미지"/>`
              : `<div class="ns-img-placeholder"><svg width="52" height="52" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="3" width="18" height="18" rx="3"/><circle cx="8.5" cy="8.5" r="1.5"/><path d="M21 15l-5-5L5 21"/></svg><span>${editable ? '클릭해 와이드 이미지를 업로드하세요' : '와이드 이미지'}</span></div>`}
          </div>
          <div class="ns-hero-meta">
            <div class="ns-kicker"${bindAttr('kicker', editable)}>${esc(slide.kicker || '')}</div>
            <h1 class="ns-title" style="font-size:32px;"${bindAttr('title', editable)}>${esc(slide.title || '')}</h1>
            <p class="ns-subtitle"${bindAttr('subtitle', editable)}>${esc(slide.subtitle || '')}</p>
          </div>
        </div>`;
    }

    if (t === 'photo_grid') {
      const photos = Array.isArray(slide.photos) ? slide.photos : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-grid-3">
          ${photos.map((ph, i) => `
            <div class="ns-photo-card">
              <div class="ns-img-frame ns-photo-frame${editable ? ' editable' : ''}" ${editable ? `data-upload-slot="${i}"` : ''}>
                ${ph.imageUrl
                  ? `<img src="${esc(ph.imageUrl)}" alt="${esc(ph.title || '')}"/>`
                  : `<div class="ns-img-placeholder"><svg width="36" height="36" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="3" width="18" height="18" rx="3"/><circle cx="8.5" cy="8.5" r="1.5"/><path d="M21 15l-5-5L5 21"/></svg><span>${editable ? '클릭해 업로드' : '사진'}</span></div>`}
              </div>
              <div class="ns-card-title"${bindAttr(`photos.${i}.title`, editable)}>${esc(ph.title || '')}</div>
              <div class="ns-card-body"${bindAttr(`photos.${i}.caption`, editable)}>${esc(ph.caption || '')}</div>
            </div>
          `).join('')}
        </div>`;
    }

    if (t === 'team') {
      const members = Array.isArray(slide.members) ? slide.members : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-grid-3">
          ${members.map((m, i) => `
            <div class="ns-card ns-team-card">
              <div class="ns-avatar-circle"${bindAttr(`members.${i}.initials`, editable)}>${esc(m.initials || 'TM')}</div>
              <div class="ns-card-title lg"${bindAttr(`members.${i}.name`, editable)}>${esc(m.name || '')}</div>
              <div class="ns-team-role"${bindAttr(`members.${i}.role`, editable)}>${esc(m.role || '')}</div>
              <div class="ns-card-body" style="text-align:center;"${bindAttr(`members.${i}.bio`, editable)}>${esc(m.bio || '')}</div>
            </div>
          `).join('')}
        </div>`;
    }

    if (t === 'faq') {
      const qas = Array.isArray(slide.qas) ? slide.qas : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-faq-list">
          ${qas.map((qa, i) => `
            <div class="ns-faq-item">
              <div class="ns-faq-q">
                <span class="ns-q-badge">Q</span>
                <span${bindAttr(`qas.${i}.q`, editable)}>${esc(qa.q || '')}</span>
              </div>
              <div class="ns-faq-a"${bindAttr(`qas.${i}.a`, editable)}>${esc(qa.a || '')}</div>
            </div>
          `).join('')}
        </div>`;
    }

    return headerHtml(slide, editable);
  }

  function renderSlideHtml(slide, deckMeta, idx, total, editable = false, selectedFreeId = null, pointEditState = null) {
    const C = root.NewtHtmlSlidesCatalog;
    const theme = (C && C.resolveDeckTheme ? C.resolveDeckTheme(deckMeta) : ((C && C.THEMES[deckMeta?.theme]) || (C && C.THEMES.navy) || {}));
    const ds = getDesignSystem(deckMeta);
    const isInv = slide.variant === 'inverted';
    const isFullHero = ['cover', 'section', 'closing', 'quote', 'blank', 'big_number'].includes(slide.type);
    const showFoot = !isFullHero && (deckMeta?.showNumbers !== false || deckMeta?.footer);
    const cls = `ns-slide ns-type-${esc(slide.type || 'three_col')}${isInv ? ' ns-inverted' : ''} ns-surf-${esc(ds.surface)} ns-typo-${esc(ds.typo)}${ds.meshBg ? ' ns-mesh-bg' : ''}`;
    const customBgCss = slide.customBg ? `background:${esc(slide.customBg)};` : '';
    _curRenderSlide = slide;
    let innerHtml = '';
    try {
      innerHtml = renderSlideInner(slide, theme, editable);
    } finally {
      _curRenderSlide = null;
    }
    const freeHtml = renderFreeItemsHtml(slide, theme, editable, selectedFreeId, pointEditState);
    const tcfg = getTooltipConfig(deckMeta);
    const tipMaxW = Math.max(180, Math.min(520, Number(tcfg.maxWidth) || 320));
    const tipAttrs = `data-tip-enabled="${tcfg.enabled ? '1' : '0'}" data-tip-badge="${tcfg.enabled && tcfg.showBadge ? '1' : '0'}" data-tip-style="${esc(tcfg.style)}" data-tip-pos="${esc(tcfg.position)}" data-tip-maxw="${tipMaxW}"`;
    return `
      <section class="${cls}" style="${themeVarsStyle(theme)}${customBgCss}" data-slide-index="${idx}" ${tipAttrs}>
        <div class="ns-slide-content">${innerHtml}</div>
        ${freeHtml}
        ${showFoot ? `<div class="ns-footer"><span>${esc(deckMeta?.footer || '')}</span><span>${deckMeta?.showNumbers !== false ? `${idx + 1} / ${total}` : ''}</span></div>` : ''}
      </section>
    `;
  }

  const SLIDE_CORE_CSS = `
.ns-slide{position:relative;width:1280px;height:720px;box-sizing:border-box;overflow:hidden;background:var(--ns-bg);color:var(--ns-text);font-family:'Pretendard',-apple-system,BlinkMacSystemFont,'Apple SD Gothic Neo','Noto Sans KR','Malgun Gothic',sans-serif;display:flex;flex-direction:column;line-height:1.45;}
.ns-slide.ns-inverted{background:var(--ns-inv-bg);color:var(--ns-inv-text);}
.ns-slide *{box-sizing:border-box;}
.ns-slide [contenteditable="true"]:focus{outline:2px dashed var(--ns-accent);outline-offset:3px;border-radius:4px;}
.ns-slide-content{flex:1;min-height:0;padding:54px 66px 40px;display:flex;flex-direction:column;position:relative;z-index:2;}
.ns-type-cover .ns-slide-content,.ns-type-section .ns-slide-content,.ns-type-closing .ns-slide-content,.ns-type-quote .ns-slide-content{justify-content:center;padding:70px 88px;}
.ns-cover-decor{position:absolute;top:-160px;right:-160px;width:560px;height:560px;border-radius:50%;background:radial-gradient(circle,var(--ns-accent) 0%,transparent 70%);opacity:.22;pointer-events:none;z-index:1;}
.ns-cover-body,.ns-section-body,.ns-closing-body,.ns-quote-body{position:relative;z-index:2;max-width:980px;}
.ns-closing-body{margin:0 auto;text-align:center;}
.ns-pill-badge{display:inline-block;padding:8px 18px;border-radius:999px;background:var(--ns-accent);color:#fff;font-size:14px;font-weight:800;letter-spacing:.1em;margin-bottom:24px;}
.ns-cover-title{font-size:58px;font-weight:800;line-height:1.18;letter-spacing:-.025em;margin:0 0 22px;}
.ns-cover-subtitle{font-size:24px;line-height:1.5;margin:0;color:var(--ns-muted);}
.ns-inverted .ns-cover-subtitle,.ns-inverted .ns-subtitle,.ns-inverted .ns-section-sub{color:var(--ns-inv-muted);}
.ns-cover-rule{width:92px;height:5px;border-radius:3px;background:var(--ns-accent);margin:30px 0 22px;}
.ns-closing-body .ns-cover-rule{margin:28px auto;}
.ns-cover-meta{font-size:18px;font-weight:600;color:var(--ns-muted);margin-top:16px;}
.ns-inverted .ns-cover-meta{color:var(--ns-inv-muted);}
.ns-closing-actions{display:flex;justify-content:center;gap:14px;flex-wrap:wrap;margin:28px 0 12px;}
.ns-closing-chip{padding:12px 22px;border-radius:12px;background:var(--ns-surface);border:1px solid var(--ns-border);font-size:16px;font-weight:600;}
.ns-inverted .ns-closing-chip{background:var(--ns-inv-surface);border-color:rgba(255,255,255,.16);color:var(--ns-inv-text);}
.ns-section-num{font-size:96px;font-weight:900;line-height:1;color:var(--ns-accent);opacity:.85;margin-bottom:14px;font-variant-numeric:tabular-nums;}
.ns-section-title{font-size:52px;font-weight:800;margin:0;letter-spacing:-.02em;}
.ns-section-sub{font-size:22px;margin:0;color:var(--ns-muted);max-width:760px;}
.ns-header{margin-bottom:28px;flex-shrink:0;}
.ns-kicker{font-size:13px;font-weight:800;letter-spacing:.12em;text-transform:uppercase;color:var(--ns-accent);margin-bottom:8px;}
.ns-title{font-size:38px;font-weight:800;line-height:1.2;letter-spacing:-.02em;margin:0 0 8px;}
.ns-subtitle{font-size:18px;margin:0;color:var(--ns-muted);}
.ns-footer{height:40px;padding:0 66px 14px;display:flex;align-items:center;justify-content:space-between;font-size:13px;font-weight:600;color:var(--ns-muted);flex-shrink:0;z-index:2;}
.ns-inverted .ns-footer{color:var(--ns-inv-muted);}
.ns-card{background:var(--ns-surface);border:1px solid var(--ns-border);border-radius:16px;padding:24px 26px;display:flex;flex-direction:column;gap:10px;}
.ns-inverted .ns-card,.ns-inverted .ns-kpi-card,.ns-inverted .ns-agenda-card,.ns-inverted .ns-comp-card,.ns-inverted .ns-chart-box,.ns-inverted .ns-insight-card,.ns-inverted .ns-process-step{background:var(--ns-inv-surface);border-color:rgba(255,255,255,.15);}
.ns-card-accent-top{border-top:5px solid var(--ns-accent);}
.ns-card-kicker{font-size:12px;font-weight:800;color:var(--ns-accent);letter-spacing:.08em;text-transform:uppercase;}
.ns-card-title{font-size:20px;font-weight:800;line-height:1.3;}
.ns-card-title.lg{font-size:23px;}
.ns-card-body{font-size:16px;color:var(--ns-muted);line-height:1.58;}
.ns-inverted .ns-card-body{color:var(--ns-inv-muted);}
.ns-num-badge{display:inline-flex;align-items:center;justify-content:center;width:44px;height:44px;border-radius:12px;background:var(--ns-accent);color:#fff;font-size:18px;font-weight:800;flex-shrink:0;font-variant-numeric:tabular-nums;}
.ns-agenda-grid{display:grid;grid-template-columns:1fr 1fr;gap:20px;flex:1;align-content:center;}
.ns-agenda-card{background:var(--ns-surface);border:1px solid var(--ns-border);border-radius:16px;padding:24px 26px;display:flex;align-items:flex-start;gap:18px;}
.ns-exec-headline{background:var(--ns-primary);color:#fff;padding:24px 32px;border-radius:16px;font-size:24px;font-weight:700;line-height:1.45;margin-bottom:24px;flex-shrink:0;}
.ns-grid-3{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:22px;flex:1;align-items:stretch;}
.ns-pillar-card{justify-content:space-between;padding:28px;}
.ns-pillar-hl{margin-top:auto;padding-top:14px;border-top:1px solid var(--ns-border);font-size:22px;font-weight:800;color:var(--ns-accent);font-variant-numeric:tabular-nums;}
.ns-kpi-grid{display:grid;gap:20px;flex:1;align-items:center;}
.ns-kpi-card{background:var(--ns-surface);border:1px solid var(--ns-border);border-radius:18px;padding:30px 24px;display:flex;flex-direction:column;gap:10px;border-top:5px solid var(--ns-primary);}
.ns-kpi-label{font-size:15px;font-weight:700;color:var(--ns-muted);}
.ns-inverted .ns-kpi-label,.ns-inverted .ns-kpi-note{color:var(--ns-inv-muted);}
.ns-kpi-value{font-size:44px;font-weight:900;letter-spacing:-.03em;line-height:1.1;font-variant-numeric:tabular-nums;color:var(--ns-primary);}
.ns-inverted .ns-kpi-value{color:var(--ns-inv-text);}
.ns-kpi-delta{display:inline-block;align-self:flex-start;padding:4px 12px;border-radius:999px;font-size:14px;font-weight:800;}
.ns-kpi-delta.up{background:#dcfce7;color:#166534;}
.ns-kpi-delta.down{background:#fee2e2;color:#991b1b;}
.ns-kpi-delta.flat{background:var(--ns-accent-soft);color:var(--ns-accent);}
.ns-kpi-note{font-size:14px;color:var(--ns-muted);line-height:1.4;}
.ns-insight-bar{margin-top:20px;padding:16px 24px;border-radius:12px;background:var(--ns-accent-soft);border-left:5px solid var(--ns-accent);font-size:17px;font-weight:700;flex-shrink:0;}
.ns-inverted .ns-insight-bar{background:var(--ns-inv-surface);color:var(--ns-inv-text);}
.ns-chart-split{display:grid;grid-template-columns:1.58fr 1fr;gap:24px;flex:1;min-height:0;}
.ns-chart-box{background:var(--ns-surface);border:1px solid var(--ns-border);border-radius:16px;padding:20px 22px;display:flex;flex-direction:column;min-height:0;}
.ns-chart-title{font-size:17px;font-weight:800;margin-bottom:10px;}
.ns-chart-canvas{flex:1;display:flex;align-items:center;justify-content:center;min-height:0;}
.ns-chart-svg{width:100%;height:100%;max-height:360px;}
.ns-chart-insights{display:flex;flex-direction:column;gap:14px;justify-content:center;}
.ns-insight-card{background:var(--ns-surface);border:1px solid var(--ns-border);border-left:4px solid var(--ns-accent);border-radius:12px;padding:18px 20px;display:flex;flex-direction:column;gap:6px;}
.ns-table-wrap{flex:1;overflow:hidden;border-radius:14px;border:1px solid var(--ns-border);background:var(--ns-surface);}
.ns-inverted .ns-table-wrap{background:var(--ns-inv-surface);border-color:rgba(255,255,255,.16);}
.ns-table{width:100%;border-collapse:collapse;font-size:17px;}
.ns-table th,.ns-table td{padding:16px 20px;text-align:left;border-bottom:1px solid var(--ns-border);}
.ns-inverted .ns-table td,.ns-inverted .ns-table th{border-color:rgba(255,255,255,.14);}
.ns-table thead th{background:var(--ns-primary);color:#fff;font-weight:700;font-size:16px;}
.ns-table tbody tr:last-child td{border-bottom:none;}
.ns-table .ns-first-col{font-weight:700;}
.ns-table td.ns-hl-col{background:var(--ns-accent-soft);font-weight:800;color:var(--ns-primary);}
.ns-table th.ns-hl-col{background:var(--ns-accent);}
.ns-footnote{font-size:13.5px;color:var(--ns-muted);margin-top:12px;flex-shrink:0;}
.ns-two-col{display:grid;grid-template-columns:1fr 1fr;gap:24px;flex:1;}
.ns-comp-card{background:var(--ns-surface);border:1px solid var(--ns-border);border-radius:16px;padding:28px 30px;display:flex;flex-direction:column;gap:14px;}
.ns-comp-card.accent{border-color:var(--ns-accent);border-width:2px;}
.ns-comp-tag{display:inline-block;align-self:flex-start;padding:5px 12px;border-radius:999px;font-size:12px;font-weight:800;letter-spacing:.08em;}
.ns-comp-tag.muted{background:rgba(100,116,139,.14);color:var(--ns-muted);}
.ns-comp-tag.accent{background:var(--ns-accent);color:#fff;}
.ns-comp-title{font-size:24px;font-weight:800;margin:0;}
.ns-bullet-list{margin:0;padding-left:22px;display:flex;flex-direction:column;gap:14px;font-size:18px;line-height:1.5;}
.ns-bullet-list.compact{gap:10px;font-size:16.5px;}
.ns-bullet-list.lg{gap:18px;font-size:20px;}
.ns-swot-grid{display:grid;grid-template-columns:1fr 1fr;gap:18px;flex:1;}
.ns-swot-card{background:var(--ns-surface);border:1px solid var(--ns-border);border-top:5px solid var(--sw-col);border-radius:14px;padding:22px 24px;display:flex;flex-direction:column;gap:12px;}
.ns-inverted .ns-swot-card{background:var(--ns-inv-surface);border-color:rgba(255,255,255,.15);}
.ns-swot-head{display:flex;align-items:center;gap:12px;}
.ns-swot-key{width:36px;height:36px;border-radius:10px;background:var(--sw-col);color:#fff;font-size:18px;font-weight:900;display:inline-flex;align-items:center;justify-content:center;}
.ns-swot-title{font-size:20px;font-weight:800;}
.ns-quote-text{font-size:40px;font-weight:800;line-height:1.36;letter-spacing:-.02em;margin:16px 0 28px;border:none;padding:0;}
.ns-quote-attr{display:flex;align-items:center;gap:14px;font-size:19px;}
.ns-quote-attr span{color:var(--ns-muted);}
.ns-inverted .ns-quote-attr span{color:var(--ns-inv-muted);}
.ns-quote-stats{display:flex;gap:36px;margin-top:44px;padding-top:26px;border-top:1px solid var(--ns-border);}
.ns-inverted .ns-quote-stats{border-color:rgba(255,255,255,.18);}
.ns-qs-val{font-size:34px;font-weight:900;color:var(--ns-accent);font-variant-numeric:tabular-nums;}
.ns-qs-lbl{font-size:14px;color:var(--ns-muted);margin-top:4px;}
.ns-inverted .ns-qs-lbl{color:var(--ns-inv-muted);}
.ns-process-row{display:flex;align-items:stretch;gap:10px;flex:1;padding:18px 0;}
.ns-process-step{flex:1;background:var(--ns-surface);border:1px solid var(--ns-border);border-radius:16px;padding:28px 22px;display:flex;flex-direction:column;gap:14px;}
.ns-process-arrow{display:flex;align-items:center;justify-content:center;font-size:28px;font-weight:900;color:var(--ns-accent);flex-shrink:0;}
.ns-timeline-wrap{position:relative;flex:1;display:flex;flex-direction:column;justify-content:center;padding:16px 0;}
.ns-timeline-grid{display:grid;gap:20px;position:relative;z-index:2;}
.ns-timeline-line{position:absolute;top:52px;left:8%;right:8%;height:4px;background:var(--ns-accent);opacity:.45;border-radius:2px;z-index:1;cursor:pointer;}
.ns-timeline-line::after{content:"";position:absolute;inset:-12px 0;}
.ns-timeline-item{position:relative;z-index:2;display:flex;flex-direction:column;align-items:center;gap:16px;}
.ns-tl-date{font-size:20px;font-weight:900;color:var(--ns-accent);font-variant-numeric:tabular-nums;}
.ns-tl-dot{position:relative;z-index:2;width:18px;height:18px;border-radius:50%;background:var(--ns-accent);border:4px solid var(--ns-bg);box-shadow:0 0 0 2px var(--ns-accent);cursor:pointer;}
.ns-tl-dot::after{content:"";position:absolute;inset:-10px;border-radius:50%;}
.ns-tl-card{width:100%;min-height:210px;}
.ns-status-pill{border:none;border-radius:999px;padding:5px 14px;font-size:13.5px;font-weight:800;cursor:pointer;font-family:inherit;}
.ns-status-pill.done{background:#dcfce7;color:#166534;}
.ns-status-pill.prog{background:#dbeafe;color:#1d4ed8;}
.ns-status-pill.todo{background:#f1f5f9;color:#475569;}
.ns-img-split{display:grid;grid-template-columns:1.15fr 1fr;gap:36px;flex:1;min-height:0;align-items:center;}
.ns-img-split.left{grid-template-columns:1fr 1.15fr;}
.ns-split-text{display:flex;flex-direction:column;justify-content:center;min-height:0;}
.ns-split-media{display:flex;flex-direction:column;gap:10px;height:100%;justify-content:center;min-height:0;}
.ns-img-frame{flex:1;max-height:460px;min-height:300px;border-radius:18px;border:1px solid var(--ns-border);background:var(--ns-surface);overflow:hidden;display:flex;align-items:center;justify-content:center;}
.ns-img-frame.editable{cursor:pointer;}
.ns-img-frame img{width:100%;height:100%;object-fit:cover;display:block;}
.ns-img-placeholder{display:flex;flex-direction:column;align-items:center;gap:12px;color:var(--ns-muted);font-size:15px;font-weight:600;padding:24px;text-align:center;}
.ns-img-caption{font-size:14px;color:var(--ns-muted);text-align:center;}
.ns-free-layer{position:absolute;inset:0;pointer-events:none;z-index:20;}
.ns-free-item{position:absolute;box-sizing:border-box;pointer-events:auto;cursor:move;transform-origin:center center;display:flex;align-items:center;justify-content:center;padding:8px 12px;}
.ns-free-item.ns-free-line,.ns-free-item.ns-free-arrow,.ns-free-item.ns-free-image{padding:0;}
.ns-free-item.ns-free-chart{padding:12px 14px;flex-direction:column;align-items:stretch;justify-content:flex-start;}
.ns-free-item.selected{outline:2px solid #4f46e5;outline-offset:1px;}
.ns-free-text{width:100%;height:100%;display:flex;flex-direction:column;white-space:pre-wrap;word-break:keep-all;overflow-wrap:break-word;outline:none;line-height:1.35;user-select:text;cursor:text;}
.ns-free-arrow-svg{position:absolute;inset:0;width:100%;height:100%;pointer-events:none;}
.ns-free-line-bar{width:100%;border-radius:999px;pointer-events:none;}
.ns-free-chart-wrap{width:100%;height:100%;display:flex;flex-direction:column;min-height:0;}
.ns-free-chart-title{font-size:16px;font-weight:800;margin-bottom:6px;text-align:center;outline:none;flex-shrink:0;}
.ns-free-chart-svg{flex:1;min-height:0;display:flex;align-items:center;justify-content:center;}
.ns-free-chart-svg>.ns-chart-svg{width:100%;height:100%;max-height:none;}
.ns-rh{position:absolute;width:11px;height:11px;background:#fff;border:2px solid #4f46e5;border-radius:2px;z-index:35;box-sizing:border-box;}
.ns-rh[data-dir="nw"]{top:-6px;left:-6px;cursor:nwse-resize;}
.ns-rh[data-dir="n"]{top:-6px;left:50%;margin-left:-5.5px;cursor:ns-resize;}
.ns-rh[data-dir="ne"]{top:-6px;right:-6px;cursor:nesw-resize;}
.ns-rh[data-dir="e"]{top:50%;right:-6px;margin-top:-5.5px;cursor:ew-resize;}
.ns-rh[data-dir="se"]{bottom:-6px;right:-6px;cursor:nwse-resize;}
.ns-rh[data-dir="s"]{bottom:-6px;left:50%;margin-left:-5.5px;cursor:ns-resize;}
.ns-rh[data-dir="sw"]{bottom:-6px;left:-6px;cursor:nesw-resize;}
.ns-rh[data-dir="w"]{top:50%;left:-6px;margin-top:-5.5px;cursor:ew-resize;}
.ns-rot-handle{position:absolute;top:-28px;left:50%;width:12px;height:12px;margin-left:-6px;border-radius:50%;background:#fff;border:2px solid #4f46e5;cursor:grab;z-index:35;}
.ns-rot-handle::after{content:'';position:absolute;top:10px;left:50%;width:1.5px;height:12px;background:#4f46e5;transform:translateX(-50%);}
.ns-blank-hint{flex:1;display:flex;align-items:center;justify-content:center;border:2px dashed var(--ns-border);border-radius:16px;color:var(--ns-muted);font-size:18px;font-weight:600;text-align:center;padding:30px;}
.ns-title-body-card{flex:1;padding:34px 38px;}
.ns-edit-col{padding:30px 32px;}
.ns-body-text{font-size:20px;line-height:1.68;white-space:pre-wrap;color:var(--ns-text);}
.ns-inverted .ns-body-text{color:var(--ns-inv-text);}
.ns-bignum-wrap{display:grid;grid-template-columns:1.35fr 1fr;gap:40px;flex:1;align-items:center;}
.ns-bignum-val{font-size:128px;font-weight:900;line-height:1;letter-spacing:-.04em;color:var(--ns-accent);font-variant-numeric:tabular-nums;margin:8px 0 12px;}
.ns-bignum-lbl{font-size:26px;font-weight:800;margin-bottom:14px;}
.ns-bignum-head{font-size:20px;color:var(--ns-muted);line-height:1.5;margin:0;}
.ns-inverted .ns-bignum-head{color:var(--ns-inv-muted);}
.ns-bignum-side{display:flex;flex-direction:column;gap:20px;}
.ns-bignum-subcard{padding:28px 30px;}
.ns-bignum-subval{font-size:38px;font-weight:900;color:var(--ns-accent);font-variant-numeric:tabular-nums;}
.ns-dual-chart-grid{display:grid;grid-template-columns:1fr 1fr;gap:24px;flex:1;min-height:0;}
.ns-funnel-list{display:flex;flex-direction:column;gap:18px;flex:1;justify-content:center;}
.ns-funnel-row{display:flex;align-items:center;gap:18px;}
.ns-funnel-bar{height:76px;border-radius:14px;color:#fff;padding:0 26px;display:flex;align-items:center;justify-content:space-between;min-width:260px;box-shadow:0 6px 18px rgba(15,23,42,.12);}
.ns-funnel-lbl{font-size:18px;font-weight:700;}
.ns-funnel-val{font-size:22px;font-weight:900;font-variant-numeric:tabular-nums;}
.ns-funnel-note{font-size:16px;font-weight:700;color:var(--ns-muted);white-space:nowrap;}
.ns-bento-grid{display:grid;grid-template-columns:1fr 1.15fr;gap:20px;flex:1;min-height:0;}
.ns-bento-hero{background:var(--ns-primary);color:#fff;border-radius:20px;padding:34px;display:flex;flex-direction:column;justify-content:center;gap:12px;}
.ns-pill-badge.sm{align-self:flex-start;font-size:12px;padding:5px 12px;margin-bottom:4px;}
.ns-bento-stat{font-size:76px;font-weight:900;line-height:1;font-variant-numeric:tabular-nums;}
.ns-bento-htitle{font-size:26px;font-weight:800;}
.ns-bento-hbody{font-size:16.5px;opacity:.88;line-height:1.55;}
.ns-bento-right{display:flex;flex-direction:column;gap:18px;min-height:0;}
.ns-bento-small-row{display:grid;grid-template-columns:1fr 1fr;gap:18px;flex:1;}
.ns-bento-sm{justify-content:center;align-items:flex-start;}
.ns-kpi-value.sm{font-size:38px;}
.ns-bento-wide{flex:1;justify-content:center;}
.ns-grid-4{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:18px;flex:1;}
.ns-four-card{padding:26px 22px;gap:14px;}
.ns-pros-card{border-top:5px solid #059669;}
.ns-cons-card{border-top:5px solid #dc2626;}
.ns-price-card{position:relative;padding:28px 26px;gap:10px;}
.ns-price-card.rec{border:2.5px solid var(--ns-accent);box-shadow:0 12px 32px rgba(37,99,235,.14);}
.ns-price-badge{position:absolute;top:14px;right:16px;padding:4px 12px;border-radius:999px;background:var(--ns-accent);color:#fff;font-size:12px;font-weight:800;}
.ns-price-val{font-size:34px;font-weight:900;color:var(--ns-primary);font-variant-numeric:tabular-nums;}
.ns-inverted .ns-price-val{color:var(--ns-inv-text);}
.ns-hero-img-wrap{display:flex;flex-direction:column;gap:18px;flex:1;min-height:0;}
.ns-hero-frame{flex:1;max-height:410px;min-height:280px;}
.ns-hero-meta{flex-shrink:0;}
.ns-photo-card{display:flex;flex-direction:column;gap:10px;min-height:0;}
.ns-photo-frame{flex:1;min-height:270px;max-height:330px;}
.ns-team-card{align-items:center;justify-content:center;padding:34px 24px;gap:12px;}
.ns-avatar-circle{width:86px;height:86px;border-radius:50%;background:var(--ns-primary);color:#fff;font-size:28px;font-weight:900;display:flex;align-items:center;justify-content:center;margin-bottom:6px;}
.ns-team-role{font-size:15px;font-weight:800;color:var(--ns-accent);}
.ns-faq-list{display:flex;flex-direction:column;gap:16px;flex:1;justify-content:center;}
.ns-faq-item{background:var(--ns-surface);border:1px solid var(--ns-border);border-radius:14px;padding:20px 24px;display:flex;flex-direction:column;gap:8px;}
.ns-inverted .ns-faq-item{background:var(--ns-inv-surface);border-color:rgba(255,255,255,.15);}
.ns-faq-q{display:flex;align-items:center;gap:12px;font-size:20px;font-weight:800;}
.ns-q-badge{width:30px;height:30px;border-radius:8px;background:var(--ns-accent);color:#fff;font-size:15px;font-weight:900;display:inline-flex;align-items:center;justify-content:center;flex-shrink:0;}
.ns-faq-a{font-size:16.5px;color:var(--ns-muted);padding-left:42px;line-height:1.52;}
.ns-inverted .ns-faq-a{color:var(--ns-inv-muted);}
.ns-free-pin{border-radius:50%;box-shadow:0 4px 14px rgba(37,99,235,.35),0 0 0 4px rgba(37,99,235,.16);cursor:help;display:flex;align-items:center;justify-content:center;font-family:Georgia,serif;font-style:italic;}
.ns-free-shape{overflow:visible;}
.ns-free-shape-svg{position:absolute;inset:0;width:100%;height:100%;overflow:visible;pointer-events:none;z-index:1;}
.ns-free-table-wrap{width:100%;height:100%;overflow:hidden;border-radius:inherit;}
.ns-free-table{width:100%;height:100%;border-collapse:collapse;font-size:inherit;}
.ns-free-table th,.ns-free-table td{padding:9px 12px;border-bottom:1px solid var(--ns-border);text-align:left;vertical-align:middle;}
.ns-free-table tbody tr:last-child td{border-bottom:none;}
.ns-free-table.striped tbody tr:nth-child(even) td:not(.hl){background:rgba(148,163,184,0.08);}
.ns-free-table td.hl{background:var(--ns-accent-soft);font-weight:800;color:var(--ns-primary);}
.ns-inverted .ns-free-table td.hl{background:var(--ns-inv-surface);color:var(--ns-inv-text);}
.ns-free-icon-wrap{width:100%;height:100%;display:flex;align-items:center;justify-content:center;padding:18%;pointer-events:none;}
.ns-vec-icon{width:100%;height:100%;display:block;}
.ns-free-kpi{width:100%;height:100%;padding:16px 20px;display:flex;flex-direction:column;justify-content:center;gap:4px;}
.ns-fkpi-row{display:flex;align-items:baseline;justify-content:space-between;gap:10px;}
.ns-fkpi-lbl{font-size:13.5px;font-weight:700;color:var(--ns-muted);}
.ns-inverted .ns-fkpi-lbl{color:var(--ns-inv-muted);}
.ns-fkpi-val{font-size:34px;font-weight:900;line-height:1.05;font-variant-numeric:tabular-nums;}
.ns-inverted .ns-fkpi-val{color:var(--ns-inv-text)!important;}
.ns-fkpi-pct{font-size:20px;font-weight:900;font-variant-numeric:tabular-nums;}
.ns-fkpi-delta{padding:4px 10px;border-radius:999px;background:#dcfce7;color:#166534;font-size:12.5px;font-weight:800;white-space:nowrap;}
.ns-fkpi-delta.neg{background:#fee2e2;color:#991b1b;}
.ns-kpi-prog-track{width:100%;height:12px;border-radius:999px;background:var(--ns-border);overflow:hidden;}
.ns-kpi-prog-fill{height:100%;border-radius:999px;}
/* Design System: Surfaces (v30) */
.ns-surf-elevated .ns-card,.ns-surf-elevated .ns-kpi-card,.ns-surf-elevated .ns-agenda-card,.ns-surf-elevated .ns-comp-card,.ns-surf-elevated .ns-chart-box,.ns-surf-elevated .ns-insight-card,.ns-surf-elevated .ns-process-step,.ns-surf-elevated .ns-faq-item,.ns-surf-elevated .ns-swot-card{border:none;border-radius:20px;box-shadow:0 12px 30px rgba(15,23,42,.08),0 2px 6px rgba(15,23,42,.04);}
.ns-surf-glass .ns-card,.ns-surf-glass .ns-kpi-card,.ns-surf-glass .ns-agenda-card,.ns-surf-glass .ns-comp-card,.ns-surf-glass .ns-chart-box,.ns-surf-glass .ns-insight-card,.ns-surf-glass .ns-process-step,.ns-surf-glass .ns-faq-item,.ns-surf-glass .ns-swot-card{background:rgba(255,255,255,.64);backdrop-filter:blur(12px);border:1px solid rgba(255,255,255,.78);box-shadow:0 10px 28px rgba(15,23,42,.07);border-radius:18px;}
.ns-surf-glass.ns-inverted .ns-card,.ns-surf-glass.ns-inverted .ns-kpi-card,.ns-surf-glass.ns-inverted .ns-chart-box{background:rgba(255,255,255,.07);border-color:rgba(255,255,255,.16);}
.ns-surf-executive .ns-card,.ns-surf-executive .ns-kpi-card,.ns-surf-executive .ns-agenda-card,.ns-surf-executive .ns-comp-card,.ns-surf-executive .ns-chart-box,.ns-surf-executive .ns-insight-card,.ns-surf-executive .ns-process-step,.ns-surf-executive .ns-faq-item{border-radius:6px;border-top:4px solid var(--ns-primary);box-shadow:none;}
/* Design System: Typography Pairings (v30) */
.ns-typo-editorial .ns-title,.ns-typo-editorial .ns-cover-title,.ns-typo-editorial .ns-section-title,.ns-typo-editorial .ns-quote-text{font-family:Georgia,'Batang','Noto Serif KR',serif;letter-spacing:-.015em;font-weight:700;}
.ns-typo-classic .ns-title,.ns-typo-classic .ns-cover-title,.ns-typo-classic .ns-section-title{font-family:'Batang','Noto Serif KR',Georgia,serif;font-weight:800;}
.ns-typo-bold .ns-title,.ns-typo-bold .ns-cover-title,.ns-typo-bold .ns-section-title{font-weight:900;letter-spacing:-.04em;}
.ns-typo-bold .ns-title{font-size:42px;}
.ns-typo-bold .ns-kicker{letter-spacing:.18em;}
/* Design System: Ambient Mesh Background (v30) */
.ns-mesh-bg::before{content:"";position:absolute;inset:0;pointer-events:none;z-index:0;background:radial-gradient(circle at 88% 12%,var(--ns-accent) 0%,transparent 38%),radial-gradient(circle at 8% 88%,var(--ns-primary) 0%,transparent 42%);opacity:.11;}
.ns-mesh-bg.ns-inverted::before{opacity:.22;}
.ns-slide[data-tip-badge="1"] [data-has-tip="1"]:not(.ns-free-item){border-bottom:2px dotted var(--ns-accent);cursor:help;}
.ns-slide[data-tip-badge="1"] .ns-free-item[data-has-tip="1"]:not(.ns-free-pin){cursor:help;}
.ns-slide[data-tip-badge="1"] .ns-free-item[data-has-tip="1"]:not(.ns-free-pin)::before{content:"i";position:absolute;top:-8px;right:-8px;width:18px;height:18px;border-radius:50%;background:#2563eb;color:#fff;font-size:11px;font-weight:900;font-style:italic;font-family:Georgia,serif;display:flex;align-items:center;justify-content:center;box-shadow:0 2px 6px rgba(15,23,42,.28);pointer-events:none;z-index:35;}
.ns-tooltip-float{position:fixed;z-index:10060;pointer-events:none;opacity:0;transform:translateY(4px);transition:opacity .15s ease,transform .15s ease;padding:11px 14px;border-radius:12px;font-size:13px;line-height:1.55;max-width:320px;box-shadow:0 16px 38px rgba(15,23,42,.32);font-family:'Pretendard',-apple-system,BlinkMacSystemFont,'Noto Sans KR','Malgun Gothic',sans-serif;word-break:keep-all;}
.ns-tooltip-float.visible{opacity:1;transform:translateY(0);}
.ns-tooltip-float.style-dark{background:rgba(15,23,42,.95);color:#f8fafc;border:1px solid rgba(148,163,184,.28);backdrop-filter:blur(10px);}
.ns-tooltip-float.style-light{background:rgba(255,255,255,.98);color:#0f172a;border:1px solid #cbd5e1;box-shadow:0 16px 36px rgba(15,23,42,.18);}
.ns-tooltip-float.style-accent{background:linear-gradient(135deg,#1e3a8a,#312e81);color:#f8fafc;border:1px solid rgba(129,140,248,.45);}
.ns-tip-title{font-weight:800;font-size:13.5px;margin-bottom:4px;}
.ns-tip-body{white-space:pre-wrap;opacity:.94;}
.ns-tooltip-float.style-light .ns-tip-title{color:#1e3a5f;}
`;

  function buildStandaloneHtml(deck) {
    const safeTitle = esc(deck.title || 'NewtSlides Presentation');
    const jsonSafe = JSON.stringify(deck).replace(/<\//g, '<\\/');
    const tcfg = getTooltipConfig(deck);
    const renderedSlides = (deck.slides || [])
      .map((s, idx) => `<div class="ns-exp-slide${idx === 0 ? ' active' : ''}" data-trans="${esc(s.transition || 'fade')}" data-notes="${esc(s.notes || '')}">${renderSlideHtml(s, deck, idx, deck.slides.length, false)}</div>`)
      .join('\n');

    return `<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1.0"/>
<title>${safeTitle}</title>
<style>
${SLIDE_CORE_CSS}
html,body{margin:0;padding:0;width:100%;height:100%;background:#090d16;overflow:hidden;font-family:'Pretendard',-apple-system,BlinkMacSystemFont,'Noto Sans KR','Malgun Gothic',sans-serif;}
#deckStage{position:relative;width:100%;height:100%;display:flex;align-items:center;justify-content:center;}
.ns-exp-slide{position:absolute;transform-origin:center center;display:none;box-shadow:0 24px 70px rgba(0,0,0,.45);}
.ns-exp-slide.active{display:block;}
.ns-exp-slide.active[data-trans="fade"]{animation:nsFade .32s ease;}
.ns-exp-slide.active[data-trans="slide"]{animation:nsSlide .32s cubic-bezier(.22,1,.36,1);}
.ns-exp-slide.active[data-trans="zoom"]{animation:nsZoom .3s cubic-bezier(.22,1,.36,1);}
@keyframes nsFade{from{opacity:0}to{opacity:1}}
@keyframes nsSlide{from{opacity:.4;transform:translateX(48px) scale(var(--fit,1))}to{opacity:1;transform:translateX(0) scale(var(--fit,1))}}
@keyframes nsZoom{from{opacity:.3;transform:scale(calc(var(--fit,1) * .92))}to{opacity:1;transform:scale(var(--fit,1))}}
#progress{position:fixed;top:0;left:0;height:3px;background:#38bdf8;transition:width .22s ease;z-index:50;}
#hud{position:fixed;bottom:16px;left:50%;transform:translateX(-50%);display:flex;align-items:center;gap:8px;background:rgba(15,23,42,.82);backdrop-filter:blur(8px);color:#fff;padding:7px 14px;border-radius:999px;border:1px solid rgba(255,255,255,.14);z-index:60;font-size:13px;}
#hud button{background:rgba(255,255,255,.12);color:#fff;border:none;border-radius:999px;padding:5px 11px;cursor:pointer;font-size:12.5px;font-weight:600;font-family:inherit;}
#hud button:hover{background:rgba(255,255,255,.24);}
#hud button.hud-off{opacity:.52;}
#notesBox{position:fixed;bottom:68px;left:50%;transform:translateX(-50%);max-width:min(820px,92vw);background:rgba(15,23,42,.92);color:#f1f5f9;padding:12px 18px;border-radius:12px;font-size:13.5px;line-height:1.5;z-index:60;display:none;border:1px solid rgba(255,255,255,.16);}
#notesBox.open{display:block;}
#overview{position:fixed;inset:0;background:rgba(9,13,22,.96);z-index:80;display:none;overflow-y:auto;padding:28px;}
#overview.open{display:block;}
.ov-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:18px;max-width:1360px;margin:0 auto;}
.ov-item{cursor:pointer;border:2px solid rgba(255,255,255,.16);border-radius:10px;overflow:hidden;background:#0f172a;}
.ov-item.cur{border-color:#38bdf8;}
.ov-thumb{width:100%;aspect-ratio:16/9;position:relative;overflow:hidden;}
.ov-thumb>.ns-slide{transform-origin:top left;pointer-events:none;}
#laser{position:fixed;width:14px;height:14px;border-radius:50%;background:radial-gradient(circle,#fff 0%,#ef4444 45%,transparent 100%);box-shadow:0 0 12px 4px rgba(239,68,68,.75);pointer-events:none;transform:translate(-50%,-50%);z-index:99;display:none;}
body.laser-on,body.laser-on *{cursor:none!important;}
body.laser-on #laser{display:block;}
@page{size:13.333in 7.5in;margin:0;}
@media print{
  html,body{height:auto;overflow:visible;background:#fff;}
  #hud,#progress,#notesBox,#overview,#laser,#nsTooltipFloat{display:none!important;}
  #deckStage{display:block;}
  .ns-exp-slide{display:block!important;position:relative!important;transform:none!important;page-break-after:always;break-after:page;box-shadow:none;}
}
</style>
</head>
<body>
<div id="progress"></div>
<div id="deckStage">${renderedSlides}</div>
<div id="notesBox"></div>
<div id="overview"><div class="ov-grid" id="ovGrid"></div></div>
<div id="laser"></div>
<div id="nsTooltipFloat" class="ns-tooltip-float" role="tooltip"></div>
<div id="hud">
  <button onclick="go(-1)">◀</button>
  <span id="counter">1 / ${(deck.slides || []).length}</span>
  <button onclick="go(1)">▶</button>
  <button onclick="toggleOverview()">목록(G)</button>
  <button onclick="toggleNotes()">노트(N)</button>
  <button id="tipBtn" class="${tcfg.enabled ? '' : 'hud-off'}" onclick="toggleTooltips()">${tcfg.enabled ? '주석 ON(T)' : '주석 OFF(T)'}</button>
  <button onclick="toggleLaser()">레이저(L)</button>
  <button onclick="window.print()">PDF</button>
  <button onclick="toggleFs()">전체화면(F)</button>
</div>
<script type="application/json" id="newtslides-deck-data">${jsonSafe}</script>
<script>
(function(){
  const slides = Array.from(document.querySelectorAll('.ns-exp-slide'));
  let idx = 0, tx = 0;
  let tipsOn = ${tcfg.enabled ? 'true' : 'false'};
  const tipBadgeCfg = ${tcfg.showBadge ? 'true' : 'false'};
  const tipFloat = document.getElementById('nsTooltipFloat');
  let activeTipTarget = null;
  function hideTip(){ activeTipTarget = null; if (tipFloat) tipFloat.classList.remove('visible'); }
  function showTip(target){
    if (!tipsOn || !tipFloat || !target) return;
    const sl = target.closest('.ns-slide');
    const title = (target.dataset.tipTitle || '').trim();
    const body = (target.dataset.tipBody || '').trim();
    if (!title && !body) return;
    activeTipTarget = target;
    tipFloat.textContent = '';
    if (title) { const td = document.createElement('div'); td.className='ns-tip-title'; td.textContent=title; tipFloat.appendChild(td); }
    if (body) { const bd = document.createElement('div'); bd.className='ns-tip-body'; bd.textContent=body; tipFloat.appendChild(bd); }
    const style = sl?.dataset.tipStyle || 'dark';
    const prefPos = sl?.dataset.tipPos || 'auto';
    const maxW = Math.max(180, Math.min(520, Number(sl?.dataset.tipMaxw) || 320));
    tipFloat.className = 'ns-tooltip-float style-' + style;
    tipFloat.style.maxWidth = maxW + 'px';
    tipFloat.style.left = '-9999px'; tipFloat.style.top = '-9999px';
    tipFloat.classList.add('visible');
    const tr = target.getBoundingClientRect();
    const fr = tipFloat.getBoundingClientRect();
    const margin = 12;
    let left = tr.left + tr.width/2 - fr.width/2;
    left = Math.max(margin, Math.min(window.innerWidth - fr.width - margin, left));
    let top;
    if (prefPos === 'top') top = tr.top - fr.height - 10;
    else if (prefPos === 'bottom') top = tr.bottom + 10;
    else top = (tr.top - fr.height - 12 >= margin) ? (tr.top - fr.height - 10) : (tr.bottom + 10);
    if (top < margin) top = Math.min(window.innerHeight - fr.height - margin, tr.bottom + 10);
    if (top + fr.height > window.innerHeight - margin) top = Math.max(margin, tr.top - fr.height - 10);
    tipFloat.style.left = Math.round(left) + 'px';
    tipFloat.style.top = Math.round(top) + 'px';
  }
  window.toggleTooltips = () => {
    tipsOn = !tipsOn;
    document.querySelectorAll('.ns-slide').forEach(s => {
      s.dataset.tipEnabled = tipsOn ? '1' : '0';
      s.dataset.tipBadge = (tipsOn && tipBadgeCfg) ? '1' : '0';
    });
    const b = document.getElementById('tipBtn');
    if (b) { b.textContent = tipsOn ? '주석 ON(T)' : '주석 OFF(T)'; b.classList.toggle('hud-off', !tipsOn); }
    if (!tipsOn) hideTip();
  };
  const stageEl = document.getElementById('deckStage');
  stageEl?.addEventListener('mouseover', e => {
    const t = e.target.closest?.('[data-has-tip="1"]');
    if (t && stageEl.contains(t)) showTip(t);
  });
  stageEl?.addEventListener('mouseout', e => {
    if (!activeTipTarget) return;
    const rel = e.relatedTarget;
    if (!rel || !activeTipTarget.contains(rel)) {
      const next = rel?.closest?.('[data-has-tip="1"]');
      if (next && stageEl.contains(next)) showTip(next); else hideTip();
    }
  });
  stageEl?.addEventListener('click', e => {
    const t = e.target.closest?.('[data-has-tip="1"]');
    if (!t) { hideTip(); return; }
    if (activeTipTarget === t && tipFloat.classList.contains('visible')) hideTip();
    else showTip(t);
  });
  function fit(){
    const s = Math.min(window.innerWidth/1280, window.innerHeight/720);
    document.documentElement.style.setProperty('--fit', s);
    slides.forEach(el => { el.style.transform = 'scale('+s+')'; });
    document.querySelectorAll('.ov-thumb').forEach(th => {
      const sl = th.querySelector('.ns-slide');
      if (sl) sl.style.transform = 'scale('+(th.clientWidth/1280)+')';
    });
    hideTip();
  }
  function show(n){
    if (!slides.length) return;
    hideTip();
    idx = Math.max(0, Math.min(slides.length-1, n));
    slides.forEach((el,i) => el.classList.toggle('active', i===idx));
    document.getElementById('counter').textContent = (idx+1)+' / '+slides.length;
    document.getElementById('progress').style.width = ((idx+1)/slides.length*100)+'%';
    const note = slides[idx].dataset.notes || '발표자 노트가 없습니다.';
    document.getElementById('notesBox').textContent = '노트: ' + note;
  }
  window.go = d => show(idx + d);
  window.toggleNotes = () => document.getElementById('notesBox').classList.toggle('open');
  window.toggleLaser = () => document.body.classList.toggle('laser-on');
  window.toggleFs = () => { if(!document.fullscreenElement) document.documentElement.requestFullscreen?.(); else document.exitFullscreen?.(); };
  window.toggleOverview = () => {
    const ov = document.getElementById('overview');
    ov.classList.toggle('open');
    if (ov.classList.contains('open')) {
      const g = document.getElementById('ovGrid');
      g.innerHTML = '';
      slides.forEach((s,i)=>{
        const card = document.createElement('div');
        card.className = 'ov-item' + (i===idx?' cur':'');
        const th = document.createElement('div'); th.className='ov-thumb';
        const clone = s.querySelector('.ns-slide').cloneNode(true);
        th.appendChild(clone); card.appendChild(th);
        card.onclick = ()=>{ show(i); ov.classList.remove('open'); };
        g.appendChild(card);
      });
      requestAnimationFrame(fit);
    }
  };
  document.addEventListener('keydown', e => {
    if (e.key==='ArrowRight'||e.key===' ') { e.preventDefault(); go(1); }
    else if (e.key==='ArrowLeft') go(-1);
    else if (e.key.toLowerCase()==='g') toggleOverview();
    else if (e.key.toLowerCase()==='n') toggleNotes();
    else if (e.key.toLowerCase()==='t') toggleTooltips();
    else if (e.key.toLowerCase()==='l') toggleLaser();
    else if (e.key.toLowerCase()==='f') toggleFs();
    else if (e.key==='Escape') document.getElementById('overview').classList.remove('open');
  });
  document.addEventListener('mousemove', e => {
    const l = document.getElementById('laser');
    if (l) { l.style.left=e.clientX+'px'; l.style.top=e.clientY+'px'; }
  });
  document.addEventListener('touchstart', e => { tx = e.touches[0].clientX; }, {passive:true});
  document.addEventListener('touchend', e => {
    const dx = e.changedTouches[0].clientX - tx;
    if (Math.abs(dx) > 50) go(dx < 0 ? 1 : -1);
  }, {passive:true});
  window.addEventListener('resize', fit);
  show(0); fit();
})();
</script>
</body>
</html>`;
  }

  root.NewtHtmlSlidesRenderer = {
    DEFAULT_DESIGN_SYSTEM,
    getDesignSystem,
    DEFAULT_TOOLTIP_CONFIG,
    getTooltipConfig,
    SLIDE_CORE_CSS,
    renderSlideHtml,
    buildStandaloneHtml,
  };
})(typeof window !== 'undefined' ? window : globalThis);
