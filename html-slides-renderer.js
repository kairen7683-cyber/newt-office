/* NewtOffice Modular HTML Presentation Studio — Pure Slide Renderer & Standalone Exporter (v26)
 * Generates identical 16:9 HTML slides inside the live editor AND offline single-file .html exports.
 */
(function (root) {
  'use strict';

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function themeVarsStyle(theme) {
    return `--ns-bg:${theme.bg};--ns-surface:${theme.surface};--ns-primary:${theme.primary};--ns-accent:${theme.accent};--ns-accent-soft:${theme.accentSoft};--ns-text:${theme.text};--ns-muted:${theme.muted};--ns-border:${theme.border};--ns-inv-bg:${theme.invBg};--ns-inv-surface:${theme.invSurface};--ns-inv-text:${theme.invText};--ns-inv-muted:${theme.invMuted};`;
  }

  function bindAttr(path, editable) {
    return editable ? ` contenteditable="true" spellcheck="false" data-bind="${esc(path)}"` : '';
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
          <div class="ns-cover-rule"></div>
          <div class="ns-cover-meta"${bindAttr('meta', editable)}>${esc(slide.meta || '')}</div>
        </div>
      `;
    }

    if (t === 'section') {
      return `
        <div class="ns-section-body">
          <div class="ns-section-num"${bindAttr('num', editable)}>${esc(slide.num || '01')}</div>
          <h1 class="ns-section-title"${bindAttr('title', editable)}>${esc(slide.title || '섹션 제목')}</h1>
          <div class="ns-cover-rule"></div>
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
          <div class="ns-chart-box">
            <div class="ns-chart-title"${bindAttr('chartTitle', editable)}>${esc(slide.chartTitle || '차트')}</div>
            <div class="ns-chart-canvas">${svg}</div>
          </div>
          <div class="ns-chart-insights">
            ${insights.map((ins, i) => `
              <div class="ns-insight-card">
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
        <div class="ns-table-wrap">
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
          ${quadrants.map((q, qi) => `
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
            <div class="ns-process-step">
              <div class="ns-num-badge"${bindAttr(`steps.${i}.num`, editable)}>${esc(st.num || String(i + 1).padStart(2, '0'))}</div>
              <div class="ns-card-title"${bindAttr(`steps.${i}.title`, editable)}>${esc(st.title || '')}</div>
              <div class="ns-card-body"${bindAttr(`steps.${i}.desc`, editable)}>${esc(st.desc || '')}</div>
            </div>
            ${i < steps.length - 1 ? '<div class="ns-process-arrow" aria-hidden="true">→</div>' : ''}
          `).join('')}
        </div>`;
    }

    if (t === 'timeline') {
      const ms = Array.isArray(slide.milestones) ? slide.milestones : [];
      return `${headerHtml(slide, editable)}
        <div class="ns-timeline-wrap">
          <div class="ns-timeline-line"></div>
          <div class="ns-timeline-grid" style="grid-template-columns:repeat(${Math.max(2, ms.length)},minmax(0,1fr));">
            ${ms.map((m, i) => `
              <div class="ns-timeline-item">
                <div class="ns-tl-date"${bindAttr(`milestones.${i}.date`, editable)}>${esc(m.date || '')}</div>
                <div class="ns-tl-dot"></div>
                <div class="ns-card ns-tl-card">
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
        <div class="ns-table-wrap">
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

    return headerHtml(slide, editable);
  }

  function renderSlideHtml(slide, deckMeta, idx, total, editable = false) {
    const C = root.NewtHtmlSlidesCatalog;
    const theme = (C && C.THEMES[deckMeta?.theme]) || (C && C.THEMES.navy) || {};
    const isInv = slide.variant === 'inverted';
    const isFullHero = ['cover', 'section', 'closing', 'quote'].includes(slide.type);
    const showFoot = !isFullHero && (deckMeta?.showNumbers !== false || deckMeta?.footer);
    const cls = `ns-slide ns-type-${esc(slide.type || 'three_col')}${isInv ? ' ns-inverted' : ''}`;
    return `
      <section class="${cls}" style="${themeVarsStyle(theme)}" data-slide-index="${idx}">
        <div class="ns-slide-content">${renderSlideInner(slide, theme, editable)}</div>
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
.ns-timeline-line{position:absolute;top:72px;left:6%;right:6%;height:4px;background:var(--ns-accent);opacity:.35;border-radius:2px;}
.ns-timeline-grid{display:grid;gap:20px;position:relative;z-index:2;}
.ns-timeline-item{display:flex;flex-direction:column;align-items:center;gap:16px;}
.ns-tl-date{font-size:20px;font-weight:900;color:var(--ns-accent);font-variant-numeric:tabular-nums;}
.ns-tl-dot{width:18px;height:18px;border-radius:50%;background:var(--ns-accent);border:4px solid var(--ns-bg);box-shadow:0 0 0 2px var(--ns-accent);}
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
`;

  function buildStandaloneHtml(deck) {
    const safeTitle = esc(deck.title || 'NewtSlides Presentation');
    const jsonSafe = JSON.stringify(deck).replace(/<\//g, '<\\/');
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
  #hud,#progress,#notesBox,#overview,#laser{display:none!important;}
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
<div id="hud">
  <button onclick="go(-1)">◀</button>
  <span id="counter">1 / ${(deck.slides || []).length}</span>
  <button onclick="go(1)">▶</button>
  <button onclick="toggleOverview()">목록(G)</button>
  <button onclick="toggleNotes()">노트(N)</button>
  <button onclick="toggleLaser()">레이저(L)</button>
  <button onclick="window.print()">PDF</button>
  <button onclick="toggleFs()">전체화면(F)</button>
</div>
<script type="application/json" id="newtslides-deck-data">${jsonSafe}</script>
<script>
(function(){
  const slides = Array.from(document.querySelectorAll('.ns-exp-slide'));
  let idx = 0, tx = 0;
  function fit(){
    const s = Math.min(window.innerWidth/1280, window.innerHeight/720);
    document.documentElement.style.setProperty('--fit', s);
    slides.forEach(el => { el.style.transform = 'scale('+s+')'; });
    document.querySelectorAll('.ov-thumb').forEach(th => {
      const sl = th.querySelector('.ns-slide');
      if (sl) sl.style.transform = 'scale('+(th.clientWidth/1280)+')';
    });
  }
  function show(n){
    if (!slides.length) return;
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
    SLIDE_CORE_CSS,
    renderSlideHtml,
    buildStandaloneHtml,
  };
})(typeof window !== 'undefined' ? window : globalThis);
