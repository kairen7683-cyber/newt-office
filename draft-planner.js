/* ============================================================================
 * NewtOffice — Program Plan & Internal Draft Auto-Generator (draft-planner.js)
 * Exposes window.NewtDraftPlanner
 * ============================================================================ */
(function () {
  'use strict';

  const STORAGE_KEYS = {
    ORG: 'newt_draft_org_settings_v1',
    CURRENT: 'newt_draft_current_v1',
    LIBRARY: 'newt_draft_library_v1',
  };

  const DEFAULT_ORG_SETTINGS = {
    orgName: '보물섬 그룹홈',
    docPrefix: '보물섬',
    regulation: '보물섬그룹홈 운영규정',
    recipient: '내부기안',
    via: '',
    defaultManager: '임선민',
    directorLabel: '시설장',
    directorName: '이광자',
    ceoLabel: '대표',
    ceoName: '최신애',
    address: '우편번호 18419 경기도 화성시 병점2로 102 201동 106호',
    phone: '031-225-7196',
    email: 'bms0363@naver.com',
  };

  const SAMPLE_CHRISTMAS_DRAFT = {
    programName: '크리스마스 기념 특별 행사',
    title: '성탄절 맞이 영화 관람 및 산타 선물 증정 파티',
    dateTime: '2026.12.25',
    manager: '임선민',
    location: '병점 롯데시네마 및 보물섬그룹홈 내',
    target: '공동생활가정 아동',
    host: '이광자',
    supplies: '',
    planDate: '2026-12-01',
    purpose:
      '1.크리스마스라는 특별한 기념일을 맞아 아동들에게 즐거운 추억과 정서적 환기를 제공함.\n' +
      '2.문화 체험(영화 관람) 및 공동체 파티(산타 이벤트, 케이크 나누기)를 통해 그룹홈 내 소속감과 또래 간 유대감을 증진함.',
    goals:
      '1.참여 아동 전원(5명)이 영화 관람부터 저녁 식사, 산타 선물 증정 및 케이크 파티까지 전 일정에 즐겁게 참여함.\n' +
      '2.영화관 및 식당 등 공공시설 이용 시 정숙 유지, 질서 지키기 등 기본적인 공공장소 예절을 스스로 실천함.\n' +
      '3.산타 이벤트 및 소감 나누기를 통해 자신의 감정과 한 해의 소감을 자유롭게 표현하고 또래 및 종사자와 긍정적으로 소통함.',
    content:
      '◎영화 관람 및 간식: 상영관을 방문해 영화 <어벤져스: 둠스데이>를 관람하며 팝콘과 음료를 즐김. 사전 공공장소 예절 교육을 실시함.\n' +
      '◎저녁 식사: 영화 관람 후 인근 식당으로 이동해 함께 저녁 식사를 나누며 소통함.\n' +
      '◎산타 할아버지 방문 및 선물 증정: 보물섬그룹홈으로 복귀 후 산타 할아버지가 직접 방문해 아동 각자에게 준비한 선물 꾸러미를 증정함.\n' +
      '◎케이크 파티 및 소감 나누기: 선물 꾸러미를 확인하고 크리스마스 케이크를 함께 나누어 먹으며 한 해를 마무리하는 소감을 나눔.',
    evaluation: '실시 유무',
    expectedEffect:
      '1.정서적 안정 및 스트레스 해소: 학업과 일상에서 벗어난 특별한 여가·문화 활동을 통해 심리적 피로감을 해소하고 정서적 만족감을 높임.\n' +
      '2.공동체 의식 및 소속감 강화: 그룹홈 내에서 함께 기념일을 축하하고 개별 선물을 주고받는 경험을 통해 따뜻한 가족적 유대감과 소속감을 형성함.\n' +
      '3.사회성 및 의사소통 능력 향상: 공공장소에서의 올바른 태도를 익히고, 관람 후 대화와 연말 덕담을 나누는 과정을 통해 타인 배려 및 감정 표현 능력을 향상함.',
  };

  const DEFAULT_OPTIONS = {
    contentMode: 'summary', // 'summary' | 'detail'
    includeAttachment: false,
    docSeq: '01',
  };

  const KOREAN_DAYS = ['일', '월', '화', '수', '목', '금', '토'];
  const KOREAN_LETTERS = ['가', '나', '다', '라', '마', '바', '사', '아', '자', '차', '카', '타', '파', '하'];

  let initialized = false;
  let orgSettings = Object.assign({}, DEFAULT_ORG_SETTINGS);
  let planState = Object.assign({}, SAMPLE_CHRISTMAS_DRAFT);
  let options = Object.assign({}, DEFAULT_OPTIONS);
  let manualOverrides = { title: null, bodyHtml: null };
  let activeDocId = null;
  let docSeqManuallySet = false;
  let mobileActivePane = 'left'; // 'left' | 'right'
  let userZoomFactor = 1.0; // multiplier on fit-to-width scale
  let externalZoomPct = 100;
  let isSharedPreview = false;
  let savedLocalSnapshot = null; // restores user's own doc when leaving shared link view
  let saveTimer = null;
  let resizeObserver = null;
  let lastFocusedPlanField = 'content';
  let currentScale = 1;

  /* Keep theme CSS vars for draft mode */
  function isDraftModeActive() {
    return document.body.classList.contains('theme-draft');
  }

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function toast(msg) {
    if (typeof window.showToast === 'function') {
      window.showToast(msg);
      return;
    }
    const el = document.getElementById('officeToast');
    if (el) {
      el.textContent = msg;
      el.classList.remove('hidden');
      clearTimeout(window.__draftToastTimer);
      window.__draftToastTimer = setTimeout(() => el.classList.add('hidden'), 2500);
    }
  }

  function safeJsonParse(raw, fallback) {
    try {
      return raw ? JSON.parse(raw) : fallback;
    } catch (_) {
      return fallback;
    }
  }

  function getTodayISO() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function makeDistributedSpans(text) {
    return Array.from(String(text || ''))
      .map((ch) => `<span>${esc(ch)}</span>`)
      .join('');
  }

  /* ==================== KOREAN OFFICIAL DOC SYNTHESIS ENGINE ==================== */
  function hasFinalConsonant(ch) {
    if (!ch) return false;
    const code = ch.charCodeAt(0);
    if (code >= 0xac00 && code <= 0xd7a3) {
      return (code - 0xac00) % 28 !== 0;
    }
    return false;
  }

  function getLastHangulChar(text) {
    const s = String(text || '').trim();
    for (let i = s.length - 1; i >= 0; i--) {
      const code = s.charCodeAt(i);
      if (code >= 0xac00 && code <= 0xd7a3) return s[i];
    }
    return '';
  }

  function josa(text, pair) {
    const parts = pair.split('/');
    const last = getLastHangulChar(text);
    if (!last) return `${text}${parts[0]}`;
    const hasBatchim = hasFinalConsonant(last);
    return `${text}${hasBatchim ? parts[0] : parts[1]}`;
  }

  function stripFinalMieum(word) {
    const s = String(word || '').trim();
    if (!s) return s;
    const irregular = {
      만듦: '만들',
      도움: '돕',
      베풂: '베풀',
      거둠: '거두',
      기쁨: '기쁘',
      즐거움: '즐겁',
      이끔: '이끌',
    };
    const lastChar = s[s.length - 1];
    const code = lastChar.charCodeAt(0);
    if (code >= 0xac00 && code <= 0xd7a3) {
      const idx = code - 0xac00;
      const jong = idx % 28;
      if (jong === 16) {
        // ㅁ jongseong
        for (const [k, v] of Object.entries(irregular)) {
          if (s.endsWith(k)) return s.slice(0, -k.length) + v;
        }
        return s.slice(0, -1) + String.fromCharCode(code - 16);
      }
      if (jong === 8 && s.endsWith('듦')) {
        return s.slice(0, -1) + '들';
      }
    }
    if (s.endsWith('만듦')) return s.slice(0, -2) + '만들';
    if (s.endsWith('도움')) return s.slice(0, -2) + '돕';
    return s;
  }

  function toPurposeClause(rawLine, connector) {
    let line = String(rawLine || '')
      .replace(/^\s*(?:\d+[.)]|①|②|③|④|⑤|⑥|⑦|⑧|⑨|⑩|[-•·◎*])\s*/, '')
      .replace(/[.。]+$/, '')
      .trim();
    if (!line) return '';

    const suffix = connector === 'and' ? '고' : '기 위하여';

    if (line.endsWith('합니다')) {
      return line.slice(0, -3) + '하' + suffix;
    }
    if (line.endsWith('됩니다')) {
      return line.slice(0, -3) + '되' + suffix;
    }
    if (line.endsWith('한다')) {
      return line.slice(0, -2) + '하' + suffix;
    }
    if (line.endsWith('된다')) {
      return line.slice(0, -2) + '되' + suffix;
    }
    if (line.endsWith('함')) {
      return line.slice(0, -1) + '하' + suffix;
    }
    if (line.endsWith('됨')) {
      return line.slice(0, -1) + '되' + suffix;
    }
    if (line.endsWith('임')) {
      return line.slice(0, -1) + '이' + suffix;
    }
    if (line.endsWith('위함')) {
      return connector === 'and' ? line.slice(0, -2) + '위하고' : line.slice(0, -2) + '위하여';
    }
    if (line.endsWith('위하여') || line.endsWith('위해')) {
      return connector === 'and' ? line.replace(/위하여$|위해$/, '위하고') : line;
    }
    if (/(높|나누|익히|기르|키우|이루|가지|보내|느끼|시키|살피|채우|줄이|넓히|밝히|지키|누리|얻)$/.test(line)) {
      return line + suffix;
    }
    if (line.endsWith('다')) {
      const stem = line.slice(0, -1);
      if (stem) return stem + suffix;
    }

    const lastChar = line[line.length - 1];
    const code = lastChar.charCodeAt(0);
    if (code >= 0xac00 && code <= 0xd7a3) {
      const jong = (code - 0xac00) % 28;
      // Nominalized verb ending in ㅁ (e.g. 높임, 나눔, 증진함, 만듦)
      if (jong === 16 || line.endsWith('만듦')) {
        return stripFinalMieum(line) + suffix;
      }
    }

    // Noun phrase fallback
    return connector === 'and' ? `${josa(line, '을/를')} 도모하고` : `${josa(line, '을/를')} 위하여`;
  }

  function convertPurposeLines(rawPurpose) {
    const lines = String(rawPurpose || '')
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (!lines.length) {
      return '대상자에게 유익하고 안전한 프로그램을 제공하기 위하여';
    }
    const picked = lines.slice(0, 2);
    if (picked.length === 1) {
      return toPurposeClause(picked[0], 'purpose');
    }
    return `${toPurposeClause(picked[0], 'and')}, ${toPurposeClause(picked[1], 'purpose')}`;
  }

  function parseFlexibleDate(str) {
    const raw = String(str || '').trim();
    if (!raw) return '';
    // Match YYYY-MM-DD / YYYY.MM.DD / YYYY/MM/DD / YYYY년 M월 D일 + optional trailing text
    const m = raw.match(/^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?(?:\s*\([일월화수목금토]\))?(.*)$/);
    if (!m) return raw;
    const year = parseInt(m[1], 10);
    const month = parseInt(m[2], 10);
    const day = parseInt(m[3], 10);
    const rest = (m[4] || '').trim();
    const dt = new Date(year, month - 1, day);
    if (dt.getFullYear() !== year || dt.getMonth() !== month - 1 || dt.getDate() !== day) {
      return raw;
    }
    const dow = KOREAN_DAYS[dt.getDay()];
    const mm = String(month).padStart(2, '0');
    const dd = String(day).padStart(2, '0');
    return `${year}년 ${mm}월 ${dd}일(${dow})${rest ? ' ' + rest : ''}`;
  }

  function formatDocDateNumbers(planDate) {
    const raw = String(planDate || '').trim();
    let y, m, d;
    const match = raw.match(/^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})/);
    if (match) {
      y = match[1];
      m = String(parseInt(match[2], 10)).padStart(2, '0');
      d = String(parseInt(match[3], 10)).padStart(2, '0');
    } else {
      const now = new Date();
      y = String(now.getFullYear());
      m = String(now.getMonth() + 1).padStart(2, '0');
      d = String(now.getDate()).padStart(2, '0');
    }
    return {
      year: y,
      compact: `${y}${m}${d}`,
      dotted: `${y}.${m}.${d}`,
    };
  }

  function buildDraftTitle(plan) {
    const dateInfo = formatDocDateNumbers(plan.planDate);
    const eventDateMatch = String(plan.dateTime || '').match(/(\d{4})/);
    const year = eventDateMatch ? eventDateMatch[1] : dateInfo.year;

    const pName = String(plan.programName || '').trim();
    const pTitle = String(plan.title || '').trim();

    let core = '';
    if (pName && pTitle) {
      core = pName === pTitle ? pName : `${pName}(${pTitle})`;
    } else {
      core = pName || pTitle || '프로그램';
    }

    const hasYear = /^\s*\d{4}년?/.test(core);
    const hasPlanWord = /(계획|보고|안내)$/.test(core);
    const prefix = hasYear ? '' : `${year}년도 `;
    const suffix = hasPlanWord ? '' : ' 실시 계획';
    return `${prefix}${core}${suffix}`.trim();
  }

  function parseContentItems(rawContent) {
    const lines = String(rawContent || '')
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter(Boolean);
    return lines.map((line) => {
      const cleaned = line.replace(/^\s*(?:◎|●|○|•|·|[-*]|\d+[.)]|①|②|③|④|⑤|⑥|⑦|⑧|⑨|⑩)\s*/, '').trim();
      const colonIdx = cleaned.indexOf(':');
      if (colonIdx > 0 && colonIdx <= 32) {
        return {
          head: cleaned.slice(0, colonIdx).trim(),
          desc: cleaned.slice(colonIdx + 1).trim(),
        };
      }
      return { head: cleaned, desc: '' };
    });
  }

  function buildInternalDraftModel(plan, org, opts) {
    const p = plan || {};
    const o = Object.assign({}, DEFAULT_ORG_SETTINGS, org || {});
    const opt = Object.assign({}, DEFAULT_OPTIONS, opts || {});
    const dateNums = formatDocDateNumbers(p.planDate);
    const draftTitle = buildDraftTitle(p);

    const pName = String(p.programName || '').trim() || '프로그램';
    const pTitle = String(p.title || '').trim();
    const purposeClause = convertPurposeLines(p.purpose);
    const formattedDateTime = parseFlexibleDate(p.dateTime) || '추후 공지';
    const location = String(p.location || '').trim() || o.orgName;
    const target = String(p.target || '').trim();
    const host = String(p.host || '').trim();
    const manager = String(p.manager || '').trim() || o.defaultManager;
    const supplies = String(p.supplies || '').trim();
    const evaluation = String(p.evaluation || '').trim() || '실시 유무';
    const contentItems = parseContentItems(p.content);

    const targetParts = [];
    if (target) targetParts.push(target);
    const staffBits = [];
    if (host) staffBits.push(`진행자: ${host}`);
    if (manager) staffBits.push(`담당자: ${manager}`);
    if (staffBits.length) {
      targetParts.push(`(${staffBits.join(', ')})`);
    }
    const targetLine = targetParts.join(' ') || '-';

    // Build dynamic 가.~바. items without skipping letters
    const rawItems = [];
    rawItems.push({
      label: '프로그램명',
      value: pTitle && pTitle !== pName ? `${pName} (${pTitle})` : pName,
      detailLines: null,
    });
    rawItems.push({
      label: '진행 일시',
      value: formattedDateTime,
      detailLines: null,
    });
    rawItems.push({
      label: '진행 장소',
      value: location,
      detailLines: null,
    });
    rawItems.push({
      label: '대상 및 진행자',
      value: targetLine,
      detailLines: null,
    });
    if (contentItems.length) {
      if (opt.contentMode === 'detail') {
        rawItems.push({
          label: '주요 내용',
          value: '',
          detailLines: contentItems.map((it) => (it.desc ? `◎ ${it.head}: ${it.desc}` : `◎ ${it.head}`)),
        });
      } else {
        rawItems.push({
          label: '주요 내용',
          value: contentItems.map((it) => it.head).join(', '),
          detailLines: null,
        });
      }
    }
    if (supplies) {
      rawItems.push({
        label: '준비물',
        value: supplies,
        detailLines: null,
      });
    }

    const subItems = rawItems.map((item, idx) => ({
      letter: KOREAN_LETTERS[idx] || String(idx + 1),
      label: item.label,
      value: item.value,
      detailLines: item.detailLines ? item.detailLines.slice() : null,
    }));

    if (!opt.includeAttachment && subItems.length) {
      const last = subItems[subItems.length - 1];
      if (last.detailLines && last.detailLines.length) {
        last.detailLines[last.detailLines.length - 1] += '  끝.';
      } else {
        last.value = `${last.value}  끝.`;
      }
    }

    const seq = String(opt.docSeq || '01').trim() || '01';
    const docNum = `${o.docPrefix}${dateNums.compact}-${seq}(${dateNums.dotted})`;
    const recvDate = `(${dateNums.dotted})`;

    const para1 = `1. 본 시설에서는 ${purposeClause} ${josa(pName, '을/를')} 실시하고자 합니다.`;
    const para2 = `2. 이에 따라 아래와 같이 ${pName} 세부 계획을 수립하여 보고 드립니다.`;
    const attachmentLine = opt.includeAttachment ? '붙임  프로그램 계획서 1부.  끝.' : '';

    return {
      orgName: o.orgName,
      recipient: o.recipient || '내부기안',
      via: o.via || '',
      title: draftTitle,
      para1,
      para2,
      subItems,
      attachmentLine,
      manager,
      directorLabel: o.directorLabel || '시설장',
      directorName: o.directorName || '',
      ceoLabel: o.ceoLabel || '대표',
      ceoName: o.ceoName || '',
      docNum,
      recvDate,
      address: o.address || '',
      phone: o.phone || '',
      email: o.email || '',
    };
  }

  function renderDraftBodyInnerHtml(model) {
    const itemsHtml = model.subItems
      .map((item) => {
        if (item.detailLines && item.detailLines.length) {
          const linesHtml = item.detailLines
            .map((ln) => `<span class="draft-subitem-detail-line">${esc(ln)}</span>`)
            .join('');
          return (
            `<div class="draft-subitem">` +
            `<div class="draft-subitem-key">${esc(item.letter)}. ${esc(item.label)}:</div>` +
            `<div class="draft-subitem-val">${linesHtml}</div>` +
            `</div>`
          );
        }
        return (
          `<div class="draft-subitem">` +
          `<div class="draft-subitem-key">${esc(item.letter)}. ${esc(item.label)}:</div>` +
          `<div class="draft-subitem-val">${esc(item.value)}</div>` +
          `</div>`
        );
      })
      .join('');

    const attachHtml = model.attachmentLine
      ? `<p class="draft-attachment-line">${esc(model.attachmentLine)}</p>`
      : '';

    return (
      `<p class="draft-para">${esc(model.para1)}</p>` +
      `<p class="draft-para">${esc(model.para2)}</p>` +
      `<div class="draft-below-heading">- 아 래 -</div>` +
      `<div class="draft-sublist">${itemsHtml}</div>` +
      attachHtml
    );
  }

  /* ==================== PERSISTENCE ==================== */
  function loadStateFromStorage() {
    const savedOrg = safeJsonParse(localStorage.getItem(STORAGE_KEYS.ORG), null);
    if (savedOrg && typeof savedOrg === 'object') {
      orgSettings = Object.assign({}, DEFAULT_ORG_SETTINGS, savedOrg);
    }

    const savedCur = safeJsonParse(localStorage.getItem(STORAGE_KEYS.CURRENT), null);
    if (savedCur && savedCur.plan && typeof savedCur.plan === 'object') {
      planState = Object.assign({}, SAMPLE_CHRISTMAS_DRAFT, savedCur.plan);
      if (savedCur.options) options = Object.assign({}, DEFAULT_OPTIONS, savedCur.options);
      if (savedCur.manualOverrides) {
        manualOverrides = {
          title: savedCur.manualOverrides.title ?? null,
          bodyHtml: savedCur.manualOverrides.bodyHtml ?? null,
        };
      }
      activeDocId = savedCur.activeDocId || null;
    } else {
      planState = Object.assign({}, SAMPLE_CHRISTMAS_DRAFT);
      options = Object.assign({}, DEFAULT_OPTIONS);
      manualOverrides = { title: null, bodyHtml: null };
      activeDocId = null;
    }
  }

  function persistCurrentState() {
    if (isSharedPreview) return; // Never overwrite user's local doc while viewing someone else's link
    try {
      localStorage.setItem(
        STORAGE_KEYS.CURRENT,
        JSON.stringify({
          plan: planState,
          options,
          manualOverrides,
          activeDocId,
          updatedAt: new Date().toISOString(),
        })
      );
      if (typeof window.markAutoSaved === 'function') window.markAutoSaved();
    } catch (_) {}
  }

  function schedulePersist() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(persistCurrentState, 300);
  }

  function saveOrgSettings(next) {
    orgSettings = Object.assign({}, DEFAULT_ORG_SETTINGS, next);
    try {
      localStorage.setItem(STORAGE_KEYS.ORG, JSON.stringify(orgSettings));
    } catch (_) {}
    renderDraftDocument(true);
    schedulePersist();
  }

  function readLibrary() {
    const arr = safeJsonParse(localStorage.getItem(STORAGE_KEYS.LIBRARY), []);
    return Array.isArray(arr) ? arr : [];
  }

  function writeLibrary(arr) {
    try {
      localStorage.setItem(STORAGE_KEYS.LIBRARY, JSON.stringify(arr));
    } catch (_) {
      toast('저장 공간이 부족합니다.');
    }
  }

  function computeNextDocSeqForDate(planDate, excludeDocId) {
    const targetCompact = formatDocDateNumbers(planDate).compact;
    const list = readLibrary();
    let maxSeq = 0;
    list.forEach((item) => {
      if (!item || (excludeDocId && item.id === excludeDocId)) return;
      const itemCompact = formatDocDateNumbers(item.plan?.planDate).compact;
      if (itemCompact !== targetCompact) return;
      const parsed = parseInt(item.options?.docSeq || '01', 10);
      if (Number.isFinite(parsed) && parsed > maxSeq) {
        maxSeq = parsed;
      }
    });
    return String(Math.min(99, maxSeq + 1)).padStart(2, '0');
  }

  function stepDocSeq(delta) {
    const cur = parseInt(options.docSeq || '1', 10);
    const base = Number.isFinite(cur) && cur > 0 ? cur : 1;
    const next = Math.max(1, Math.min(99, base + (Number(delta) || 0)));
    options.docSeq = String(next).padStart(2, '0');
    docSeqManuallySet = true;
    syncPlanFormFields();
    renderDraftDocument(false);
    persistCurrentState();
  }

  /* ==================== SHARE LINK ENCODING (#doc=...) ==================== */
  function bytesToBase64Url(bytes) {
    let bin = '';
    for (let i = 0; i < bytes.length; i++) {
      bin += String.fromCharCode(bytes[i]);
    }
    return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }

  function base64UrlToBytes(b64) {
    let s = String(b64 || '').replace(/-/g, '+').replace(/_/g, '/');
    while (s.length % 4) s += '=';
    const bin = atob(s);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  async function encodeSharePayload(obj) {
    const jsonBytes = new TextEncoder().encode(JSON.stringify(obj));
    if (typeof CompressionStream !== 'undefined') {
      try {
        const cs = new CompressionStream('deflate-raw');
        const writer = cs.writable.getWriter();
        writer.write(jsonBytes);
        writer.close();
        const buf = await new Response(cs.readable).arrayBuffer();
        return 'z:' + bytesToBase64Url(new Uint8Array(buf));
      } catch (_) {}
    }
    return 'u:' + bytesToBase64Url(jsonBytes);
  }

  async function decodeSharePayload(encoded) {
    const raw = String(encoded || '').trim();
    if (raw.startsWith('z:') && typeof DecompressionStream !== 'undefined') {
      const bytes = base64UrlToBytes(raw.slice(2));
      const ds = new DecompressionStream('deflate-raw');
      const writer = ds.writable.getWriter();
      writer.write(bytes);
      writer.close();
      const buf = await new Response(ds.readable).arrayBuffer();
      return JSON.parse(new TextDecoder().decode(buf));
    }
    if (raw.startsWith('u:')) {
      const bytes = base64UrlToBytes(raw.slice(2));
      return JSON.parse(new TextDecoder().decode(bytes));
    }
    // Legacy fallback without prefix
    const bytes = base64UrlToBytes(raw);
    return JSON.parse(new TextDecoder().decode(bytes));
  }

  async function generateShareUrl() {
    const payload = {
      v: 1,
      p: planState,
      o: orgSettings,
      opt: options,
      mo: manualOverrides.title || manualOverrides.bodyHtml ? manualOverrides : null,
    };
    const encoded = await encodeSharePayload(payload);
    const loc = window.location;
    const baseDir = loc.pathname.replace(/[^/]*$/, '');
    return `${loc.origin}${baseDir}draft.html#doc=${encoded}`;
  }

  async function tryLoadFromUrlHash() {
    const hash = window.location.hash || '';
    if (!hash.startsWith('#doc=')) return false;
    const encoded = hash.slice(5);
    if (!encoded) return false;
    try {
      const data = await decodeSharePayload(encoded);
      if (!data || typeof data !== 'object' || !data.p) return false;

      if (!isSharedPreview) {
        savedLocalSnapshot = {
          plan: Object.assign({}, planState),
          org: Object.assign({}, orgSettings),
          options: Object.assign({}, options),
          manualOverrides: Object.assign({}, manualOverrides),
          activeDocId,
        };
      }

      isSharedPreview = true;
      planState = Object.assign({}, SAMPLE_CHRISTMAS_DRAFT, data.p);
      if (data.o && typeof data.o === 'object') {
        orgSettings = Object.assign({}, DEFAULT_ORG_SETTINGS, data.o);
      }
      if (data.opt && typeof data.opt === 'object') {
        options = Object.assign({}, DEFAULT_OPTIONS, data.opt);
      }
      manualOverrides = data.mo
        ? { title: data.mo.title ?? null, bodyHtml: data.mo.bodyHtml ?? null }
        : { title: null, bodyHtml: null };

      if (window.innerWidth <= 1023) {
        mobileActivePane = 'right';
      }

      if (initialized) {
        syncAllUI();
        if (typeof window.switchOfficeMode === 'function' && !isDraftModeActive()) {
          window.switchOfficeMode('draft');
        }
      }
      return true;
    } catch (err) {
      console.error('공유 링크 해독 실패:', err);
      toast('공유 링크 데이터를 불러올 수 없습니다.');
      return false;
    }
  }

  function exitSharedPreview() {
    if (!isSharedPreview) return;
    isSharedPreview = false;
    if (savedLocalSnapshot) {
      planState = savedLocalSnapshot.plan;
      orgSettings = savedLocalSnapshot.org;
      options = savedLocalSnapshot.options;
      manualOverrides = savedLocalSnapshot.manualOverrides;
      activeDocId = savedLocalSnapshot.activeDocId;
      savedLocalSnapshot = null;
    }
    try {
      history.replaceState(null, '', window.location.pathname + window.location.search);
    } catch (_) {}
    syncAllUI();
    toast('내 작업 문서로 돌아왔습니다.');
  }

  /* ==================== DOM CONSTRUCTION ==================== */
  function buildViewMarkup() {
    return `
      <!-- Shared document non-destructive banner -->
      <div id="draftSharedBanner" class="draft-shared-banner hidden" role="status">
        <div class="draft-shared-banner-msg">
          <span>🔗</span>
          <span>공유된 문서를 보고 있습니다. (내 기존 문서는 안전하게 보관 중)</span>
        </div>
        <div class="draft-shared-banner-actions">
          <button type="button" class="draft-banner-btn primary" onclick="NewtDraftPlanner.saveSharedToLibrary()">내 문서함에 저장</button>
          <button type="button" class="draft-banner-btn" onclick="NewtDraftPlanner.exitSharedPreview()">내 작업으로 돌아가기</button>
        </div>
      </div>

      <!-- Mobile Tab Switcher (<= 1023px) -->
      <div class="draft-mobile-tabs" role="tablist" aria-label="계획서 및 내부기안 전환">
        <button type="button" class="draft-mobile-tab active" data-pane-tab="left" role="tab" aria-selected="true" onclick="NewtDraftPlanner.switchMobilePane('left')">
          📋 프로그램 계획서
        </button>
        <button type="button" class="draft-mobile-tab" data-pane-tab="right" role="tab" aria-selected="false" onclick="NewtDraftPlanner.switchMobilePane('right')">
          📄 내부기안 (자동작성)
        </button>
      </div>

      <!-- Split Workspace -->
      <div class="draft-split-workspace">
        <!-- LEFT PANE: 프로그램 계획서 -->
        <div class="draft-pane draft-pane-left active-mobile-pane" id="draftPaneLeft">
          <div class="draft-pane-header">
            <div class="draft-pane-title-wrap">
              <span class="draft-pane-title">📋 프로그램 계획서 (입력)</span>
            </div>
            <div class="draft-pane-actions">
              <button type="button" class="draft-mini-btn" onclick="NewtDraftPlanner.loadSample()" title="크리스마스 행사 예시 불러오기">예시</button>
              <button type="button" class="draft-mini-btn" onclick="NewtDraftPlanner.createBlankDraft(true)" title="새 빈 계획서 작성">새로</button>
              <button type="button" class="draft-mini-btn" onclick="NewtDraftPlanner.saveToLibrary()" title="문서함에 저장">저장</button>
              <button type="button" class="draft-mini-btn" onclick="NewtDraftPlanner.openLibraryModal()" title="저장된 문서함 열기">문서함</button>
            </div>
          </div>

          <div class="draft-pane-scroll" id="draftLeftScroll">
            <div style="width:100%;max-width:720px;">
              <div class="plan-sheet">
                <table class="plan-form-table" aria-label="프로그램 계획서 입력 양식">
                  <colgroup>
                    <col class="c1" />
                    <col class="c2" />
                    <col class="c3" />
                    <col class="c4" />
                  </colgroup>
                  <thead>
                    <tr>
                      <th colspan="4" class="plan-title-cell">프로그램 계획서</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('프로그램명')}</span></th>
                      <td colspan="3" class="plan-val-cell">
                        <input type="text" class="plan-input" data-field="programName" placeholder="예: 크리스마스 기념 특별 행사" aria-label="프로그램명" />
                        <div class="plan-print-mirror single" data-mirror="programName"></div>
                      </td>
                    </tr>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('제목')}</span></th>
                      <td colspan="3" class="plan-val-cell">
                        <input type="text" class="plan-input" data-field="title" placeholder="예: 성탄절 맞이 영화 관람 및 산타 선물 증정 파티" aria-label="제목" />
                        <div class="plan-print-mirror single" data-mirror="title"></div>
                      </td>
                    </tr>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('일시')}</span></th>
                      <td class="plan-val-cell">
                        <div class="plan-input-wrap">
                          <input type="text" class="plan-input with-picker" data-field="dateTime" placeholder="예: 2026.12.25 14:00~19:00" aria-label="일시" />
                          <button type="button" class="plan-date-btn" title="달력에서 날짜 선택" aria-label="일시 달력 선택" onclick="NewtDraftPlanner.openDatePicker('dateTime')">📅</button>
                          <input type="date" class="plan-native-date" id="planDatePickerDateTime" tabindex="-1" onchange="NewtDraftPlanner.applyPickedDate('dateTime', this.value)" />
                        </div>
                        <div class="plan-print-mirror single" data-mirror="dateTime"></div>
                      </td>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('담당자')}</span></th>
                      <td class="plan-val-cell">
                        <input type="text" class="plan-input" data-field="manager" placeholder="예: 임선민" aria-label="담당자" />
                        <div class="plan-print-mirror single" data-mirror="manager"></div>
                      </td>
                    </tr>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('장소')}</span></th>
                      <td class="plan-val-cell">
                        <textarea rows="1" class="plan-textarea" data-field="location" placeholder="예: 병점 롯데시네마 및 보물섬그룹홈 내" aria-label="장소"></textarea>
                        <div class="plan-print-mirror single" data-mirror="location"></div>
                      </td>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('대상')}</span></th>
                      <td class="plan-val-cell">
                        <input type="text" class="plan-input" data-field="target" placeholder="예: 공동생활가정 아동" aria-label="대상" />
                        <div class="plan-print-mirror single" data-mirror="target"></div>
                      </td>
                    </tr>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-center">진행자 (주최)</span></th>
                      <td class="plan-val-cell">
                        <input type="text" class="plan-input" data-field="host" placeholder="예: 이광자" aria-label="진행자 (주최)" />
                        <div class="plan-print-mirror single" data-mirror="host"></div>
                      </td>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('준비물')}</span></th>
                      <td class="plan-val-cell">
                        <input type="text" class="plan-input" data-field="supplies" placeholder="선택 입력" aria-label="준비물" />
                        <div class="plan-print-mirror single" data-mirror="supplies"></div>
                      </td>
                    </tr>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('계획일자')}</span></th>
                      <td colspan="3" class="plan-val-cell">
                        <div class="plan-input-wrap">
                          <input type="text" class="plan-input with-picker" data-field="planDate" placeholder="예: 2026-12-01" aria-label="계획일자" />
                          <button type="button" class="plan-date-btn" title="달력에서 계획일자 선택" aria-label="계획일자 달력 선택" onclick="NewtDraftPlanner.openDatePicker('planDate')">📅</button>
                          <input type="date" class="plan-native-date" id="planDatePickerPlanDate" tabindex="-1" onchange="NewtDraftPlanner.applyPickedDate('planDate', this.value)" />
                        </div>
                        <div class="plan-print-mirror single" data-mirror="planDate"></div>
                      </td>
                    </tr>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('목적')}</span></th>
                      <td colspan="3" class="plan-val-cell top-align">
                        <textarea class="plan-textarea" data-field="purpose" placeholder="1. 프로그램의 추진 배경과 목적을 입력하세요.&#10;2. 두 줄까지 내부기안 본문 2번 문장에 자동 반영됩니다." aria-label="목적"></textarea>
                        <div class="plan-print-mirror" data-mirror="purpose"></div>
                      </td>
                    </tr>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('목표')}</span></th>
                      <td colspan="3" class="plan-val-cell top-align">
                        <textarea class="plan-textarea" data-field="goals" placeholder="1. 구체적 달성 목표를 입력하세요." aria-label="목표"></textarea>
                        <div class="plan-print-mirror" data-mirror="goals"></div>
                      </td>
                    </tr>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-center">프로그램 내용</span></th>
                      <td colspan="3" class="plan-val-cell top-align">
                        <textarea class="plan-textarea" data-field="content" placeholder="◎세부 활동명: 설명 내용...&#10;(각 줄의 '제목:' 부분이 내부기안 '주요 내용'에 자동 요약됩니다)" aria-label="프로그램 내용"></textarea>
                        <div class="plan-print-mirror" data-mirror="content"></div>
                      </td>
                    </tr>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('평가방법')}</span></th>
                      <td colspan="3" class="plan-val-cell top-align">
                        <textarea class="plan-textarea" data-field="evaluation" placeholder="예: 실시 유무" aria-label="평가방법"></textarea>
                        <div class="plan-print-mirror" data-mirror="evaluation"></div>
                      </td>
                    </tr>
                    <tr>
                      <th class="plan-label-cell"><span class="plan-label-dist">${makeDistributedSpans('기대효과')}</span></th>
                      <td colspan="3" class="plan-val-cell top-align">
                        <textarea class="plan-textarea" data-field="expectedEffect" placeholder="1. 프로그램 완료 후 기대효과를 입력하세요." aria-label="기대효과"></textarea>
                        <div class="plan-print-mirror" data-mirror="expectedEffect"></div>
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
              <div class="plan-helper-note">
                <span>💡 계획일자 변경 시 시행번호·접수일이 자동 생성됩니다.</span>
                <span class="draft-seq-stepper" aria-label="시행번호 일련번호 조절">
                  <span>시행번호</span>
                  <button type="button" class="draft-seq-btn" onclick="NewtDraftPlanner.stepDocSeq(-1)" aria-label="시행번호 감소">−</button>
                  <strong id="draftDocSeqValue">-01</strong>
                  <button type="button" class="draft-seq-btn" onclick="NewtDraftPlanner.stepDocSeq(1)" aria-label="시행번호 증가">+</button>
                </span>
              </div>
            </div>
          </div>
        </div>

        <!-- RIGHT PANE: 내부기안 (A4 공식 양식) -->
        <div class="draft-pane draft-pane-right" id="draftPaneRight">
          <div class="draft-pane-header">
            <div class="draft-pane-title-wrap">
              <span class="draft-pane-title">📄 내부기안 (자동작성)</span>
              <span class="draft-sync-badge" id="draftSyncBadge">
                <i class="draft-sync-dot"></i>
                <span id="draftSyncBadgeText">실시간 자동작성 중</span>
              </span>
            </div>
            <div class="draft-pane-actions">
              <button type="button" class="draft-mini-btn warn hidden" id="draftRestoreAutoBtn" onclick="NewtDraftPlanner.restoreAutoDraft()" title="수동 수정 내용을 취소하고 계획서 기반으로 자동 재생성">↺ 자동작성 복원</button>
              <button type="button" class="draft-mini-btn" id="draftContentModeBtn" onclick="NewtDraftPlanner.toggleContentMode()" title="주요 내용 요약/상세 전환">요약</button>
              <button type="button" class="draft-mini-btn" onclick="NewtDraftPlanner.openShareModal()" title="모바일·PC 공유 링크 복사">공유</button>
              <button type="button" class="draft-mini-btn" onclick="NewtDraftPlanner.copyRichHtml('draft')" title="한글(HWP)·워드 서식 그대로 복사">복사</button>
              <button type="button" class="draft-mini-btn accent" onclick="NewtDraftPlanner.openExportModal()" title="인쇄·PDF·DOC 파일 저장">인쇄/DOC</button>
            </div>
          </div>

          <div class="draft-pane-scroll" id="draftRightScroll">
            <div class="draft-right-inner">
              <div class="draft-a4-scale-host" id="draftA4ScaleHost">
                <article class="draft-a4-sheet" id="draftA4Sheet" aria-label="내부기안 공문 미리보기">
                  <h2 class="draft-org-title" id="draftOrgTitle">보물섬 그룹홈</h2>

                  <div class="draft-meta-block">
                    <div class="draft-meta-row">
                      <span class="meta-label-dist">${makeDistributedSpans('수신인')}</span>
                      <span class="meta-colon"> : </span>
                      <span class="meta-val" id="draftRecipient">내부기안</span>
                    </div>
                    <div class="draft-meta-row">
                      <span id="draftViaLine">(경유)</span>
                    </div>
                    <div class="draft-meta-row">
                      <span class="meta-label-dist">${makeDistributedSpans('제목')}</span>
                      <span class="meta-colon"> : </span>
                      <span class="meta-val" id="draftDocTitle" contenteditable="true" spellcheck="false" title="클릭하여 제목을 직접 수정할 수 있습니다"></span>
                    </div>
                  </div>

                  <hr class="draft-divider-bar" />

                  <div class="draft-body" id="draftDocBody" contenteditable="true" spellcheck="false" title="클릭하여 본문을 직접 수정할 수 있습니다"></div>

                  <footer class="draft-footer">
                    <hr class="draft-divider-bar" />
                    <div class="draft-approval-row">
                      <div class="draft-approval-cell">
                        <span>담당</span>
                        <span id="draftFooterManager">임선민</span>
                      </div>
                      <div class="draft-approval-cell center">
                        <span id="draftFooterDirectorLabel">시설장</span>
                        <span id="draftFooterDirectorName">이광자</span>
                      </div>
                      <div class="draft-approval-cell right">
                        <span id="draftFooterCeoLabel">대표</span>
                        <span id="draftFooterCeoName">최신애</span>
                      </div>
                    </div>

                    <div class="draft-docinfo-block">
                      <div class="draft-docinfo-grid">
                        <div class="draft-docinfo-item">
                          <span class="draft-docinfo-label">시행</span>
                          <span id="draftFooterDocNum">보물섬20261201-01(2026.12.01)</span>
                        </div>
                        <div class="draft-docinfo-item">
                          <span class="draft-docinfo-label">접수</span>
                          <span id="draftFooterRecvDate">(2026.12.01)</span>
                        </div>
                      </div>
                      <div class="draft-docinfo-item" id="draftFooterAddress">우편번호 18419 경기도 화성시 병점2로 102 201동 106호</div>
                      <div class="draft-docinfo-grid">
                        <div class="draft-docinfo-item">
                          <span id="draftFooterPhone">담당자전화 031-225-7196</span>
                        </div>
                        <div class="draft-docinfo-item">
                          <span id="draftFooterEmail">담당자이메일 bms0363@naver.com</span>
                        </div>
                      </div>
                    </div>
                  </footer>
                </article>
              </div>

              <!-- Subtle zoom pill on tablet/mobile -->
              <div class="draft-zoom-bar" aria-label="미리보기 확대/축소">
                <button type="button" class="draft-zoom-btn" onclick="NewtDraftPlanner.adjustZoom(-0.15)">－</button>
                <button type="button" class="draft-zoom-btn" onclick="NewtDraftPlanner.resetZoom()" id="draftZoomLabel">맞춤</button>
                <button type="button" class="draft-zoom-btn" onclick="NewtDraftPlanner.adjustZoom(0.15)">＋</button>
              </div>
            </div>
          </div>
        </div>
      </div>

      <!-- Mobile Bottom Bar (<= 768px) -->
      <nav class="draft-mobile-bar" aria-label="모바일 기안 도구">
        <button type="button" class="draft-mbar-btn" onclick="NewtDraftPlanner.saveToLibrary()">
          <span class="mbar-icon">💾</span><span>저장</span>
        </button>
        <button type="button" class="draft-mbar-btn" onclick="NewtDraftPlanner.openLibraryModal()">
          <span class="mbar-icon">🗂️</span><span>문서함</span>
        </button>
        <button type="button" class="draft-mbar-btn" onclick="NewtDraftPlanner.openShareModal()">
          <span class="mbar-icon">🔗</span><span>공유</span>
        </button>
        <button type="button" class="draft-mbar-btn" onclick="NewtDraftPlanner.openExportModal()">
          <span class="mbar-icon">🖨️</span><span>DOC/인쇄</span>
        </button>
        <button type="button" class="draft-mbar-btn" onclick="NewtDraftPlanner.openSettingsModal()">
          <span class="mbar-icon">⚙️</span><span>설정</span>
        </button>
      </nav>
    `;
  }

  function buildModalsMarkup() {
    const root = document.createElement('div');
    root.id = 'draftModalsRoot';
    root.innerHTML = `
      <!-- Library Modal -->
      <div id="draftLibraryModal" class="draft-modal hidden" onclick="if(event.target===this) NewtDraftPlanner.closeModals();">
        <div class="draft-modal-card wide" role="dialog" aria-modal="true" aria-label="저장된 기안 문서함">
          <div class="draft-modal-header">
            <h3>🗂️ 저장된 프로그램 계획서 · 내부기안 문서함</h3>
            <button type="button" class="draft-modal-close" aria-label="닫기" onclick="NewtDraftPlanner.closeModals()">✕</button>
          </div>
          <div class="draft-modal-body">
            <div class="draft-lib-toolbar">
              <button type="button" class="draft-btn primary sm" onclick="NewtDraftPlanner.saveToLibrary(true)">현재 문서 저장</button>
              <button type="button" class="draft-btn sm" onclick="NewtDraftPlanner.exportJsonBackup()">JSON 전체 백업</button>
              <button type="button" class="draft-btn sm" onclick="NewtDraftPlanner.triggerJsonImport()">JSON 불러오기</button>
              <input type="file" id="draftJsonImportInput" hidden accept=".json,application/json" onchange="NewtDraftPlanner.handleJsonFileSelect(event)" />
            </div>
            <div id="draftLibraryListContainer"></div>
          </div>
          <div class="draft-modal-footer">
            <button type="button" class="draft-btn" onclick="NewtDraftPlanner.closeModals()">닫기</button>
          </div>
        </div>
      </div>

      <!-- Org & Approval Settings Modal -->
      <div id="draftSettingsModal" class="draft-modal hidden" onclick="if(event.target===this) NewtDraftPlanner.closeModals();">
        <div class="draft-modal-card" role="dialog" aria-modal="true" aria-label="기관 및 결재선 설정">
          <div class="draft-modal-header">
            <h3>⚙️ 기관 · 결재선 · 시행번호 설정</h3>
            <button type="button" class="draft-modal-close" aria-label="닫기" onclick="NewtDraftPlanner.closeModals()">✕</button>
          </div>
          <div class="draft-modal-body">
            <div class="draft-form-grid">
              <div class="draft-field-group">
                <label for="orgNameInput">기관명 (상단 제목)</label>
                <input id="orgNameInput" type="text" />
              </div>
              <div class="draft-field-group">
                <label for="orgPrefixInput">문서번호 접두어</label>
                <input id="orgPrefixInput" type="text" />
              </div>
              <div class="draft-field-group">
                <label for="orgRecipientInput">수신인</label>
                <input id="orgRecipientInput" type="text" />
              </div>
              <div class="draft-field-group">
                <label for="orgDocSeqInput">시행번호 일련번호 (예: 01)</label>
                <input id="orgDocSeqInput" type="text" placeholder="01" />
              </div>
              <div class="draft-field-group">
                <label for="orgManagerInput">기본 담당자명</label>
                <input id="orgManagerInput" type="text" />
              </div>
              <div class="draft-field-group">
                <label for="orgViaInput">경유 (비워두면 (경유)만 표시)</label>
                <input id="orgViaInput" type="text" />
              </div>
              <div class="draft-field-group">
                <label for="orgDirLabelInput">중간 결재 직함</label>
                <input id="orgDirLabelInput" type="text" />
              </div>
              <div class="draft-field-group">
                <label for="orgDirNameInput">중간 결재 성명</label>
                <input id="orgDirNameInput" type="text" />
              </div>
              <div class="draft-field-group">
                <label for="orgCeoLabelInput">최종 결재 직함</label>
                <input id="orgCeoLabelInput" type="text" />
              </div>
              <div class="draft-field-group">
                <label for="orgCeoNameInput">최종 결재 성명</label>
                <input id="orgCeoNameInput" type="text" />
              </div>
              <div class="draft-field-group full">
                <label for="orgAddressInput">주소</label>
                <input id="orgAddressInput" type="text" />
              </div>
              <div class="draft-field-group">
                <label for="orgPhoneInput">담당자전화</label>
                <input id="orgPhoneInput" type="text" />
              </div>
              <div class="draft-field-group">
                <label for="orgEmailInput">담당자이메일</label>
                <input id="orgEmailInput" type="text" />
              </div>
            </div>
          </div>
          <div class="draft-modal-footer">
            <button type="button" class="draft-btn" onclick="NewtDraftPlanner.resetOrgDefaults()">보물섬 기본값</button>
            <button type="button" class="draft-btn" onclick="NewtDraftPlanner.closeModals()">취소</button>
            <button type="button" class="draft-btn primary" onclick="NewtDraftPlanner.saveSettingsFromModal()">적용</button>
          </div>
        </div>
      </div>

      <!-- Share Link Modal -->
      <div id="draftShareModal" class="draft-modal hidden" onclick="if(event.target===this) NewtDraftPlanner.closeModals();">
        <div class="draft-modal-card" role="dialog" aria-modal="true" aria-label="모바일 공유 링크">
          <div class="draft-modal-header">
            <h3>🔗 모바일 / PC 공유 링크 생성</h3>
            <button type="button" class="draft-modal-close" aria-label="닫기" onclick="NewtDraftPlanner.closeModals()">✕</button>
          </div>
          <div class="draft-modal-body">
            <p style="margin-bottom:8px;font-weight:600;color:#0f172a;">아래 링크를 카카오톡이나 문자로 보내면 별도 서버 없이 모바일에서 그대로 열람할 수 있습니다.</p>
            <textarea id="draftShareUrlBox" class="draft-share-box" readonly aria-label="공유 링크 URL"></textarea>
            <div class="draft-share-note">
              • 문서 내용(계획서 + 내부기안 + 기관 정보)이 링크 안에 압축되어 안전하게 전달됩니다.<br />
              • 상대방이 링크를 열어도 상대방의 기존 저장 문서를 덮어쓰지 않습니다.<br />
              • 기기별로 다른 브라우저에서 이어서 편집하려면 링크를 열고 <strong>내 문서함에 저장</strong>을 누르세요.
            </div>
          </div>
          <div class="draft-modal-footer">
            <button type="button" class="draft-btn" onclick="NewtDraftPlanner.closeModals()">닫기</button>
            <button type="button" class="draft-btn primary" onclick="NewtDraftPlanner.copyShareUrlFromModal()">링크 복사</button>
          </div>
        </div>
      </div>

      <!-- Export / Print Chooser Modal -->
      <div id="draftExportModal" class="draft-modal hidden" onclick="if(event.target===this) NewtDraftPlanner.closeModals();">
        <div class="draft-modal-card" role="dialog" aria-modal="true" aria-label="인쇄 및 파일 저장">
          <div class="draft-modal-header">
            <h3>🖨️ 인쇄 / PDF / Word(.doc) · 한글(HWP) 내보내기</h3>
            <button type="button" class="draft-modal-close" aria-label="닫기" onclick="NewtDraftPlanner.closeModals()">✕</button>
          </div>
          <div class="draft-modal-body">
            <div class="draft-export-grid">
              <button type="button" class="draft-export-card" onclick="NewtDraftPlanner.closeModals(); NewtDraftPlanner.print('draft-only');">
                <strong>🖨️ 내부기안만 인쇄 / PDF</strong>
                <span>오른쪽 공식 내부기안 A4 1장을 인쇄하거나 PDF로 저장합니다.</span>
              </button>
              <button type="button" class="draft-export-card" onclick="NewtDraftPlanner.closeModals(); NewtDraftPlanner.print('plan-only');">
                <strong>🖨️ 프로그램 계획서만 인쇄 / PDF</strong>
                <span>왼쪽 프로그램 계획서 표 양식만 A4로 인쇄합니다.</span>
              </button>
              <button type="button" class="draft-export-card" onclick="NewtDraftPlanner.closeModals(); NewtDraftPlanner.print('draft-both');">
                <strong>🖨️ 둘 다 인쇄 (1쪽 계획서 + 2쪽 기안)</strong>
                <span>계획서와 내부기안을 순서대로 2페이지로 인쇄합니다.</span>
              </button>
              <button type="button" class="draft-export-card" onclick="NewtDraftPlanner.closeModals(); NewtDraftPlanner.exportDoc('both');">
                <strong>💾 Word / 한글(.doc) 파일 저장 (둘 다)</strong>
                <span>한글(HWP)·MS Word에서 바로 열리는 표준 .doc 파일로 저장합니다.</span>
              </button>
              <button type="button" class="draft-export-card" onclick="NewtDraftPlanner.closeModals(); NewtDraftPlanner.exportDoc('draft');">
                <strong>💾 내부기안만 .doc 저장</strong>
                <span>내부기안 양식만 .doc 파일로 내려받습니다.</span>
              </button>
              <button type="button" class="draft-export-card" onclick="NewtDraftPlanner.closeModals(); NewtDraftPlanner.exportDoc('plan');">
                <strong>💾 프로그램 계획서만 .doc 저장</strong>
                <span>프로그램 계획서 표만 .doc 파일로 내려받습니다.</span>
              </button>
              <button type="button" class="draft-export-card" onclick="NewtDraftPlanner.closeModals(); NewtDraftPlanner.copyRichHtml('draft');">
                <strong>📋 내부기안 서식 복사 (HWP/Word)</strong>
                <span>한글(HWP)이나 워드에 Ctrl+V로 붙여넣기합니다.</span>
              </button>
              <button type="button" class="draft-export-card" onclick="NewtDraftPlanner.closeModals(); NewtDraftPlanner.openInNewtWord('both');">
                <strong>📝 NewtOffice Word 탭에서 열기</strong>
                <span>Word 편집기에서 추가 편집 및 자유 서식을 적용합니다.</span>
              </button>
            </div>
          </div>
          <div class="draft-modal-footer">
            <button type="button" class="draft-btn" onclick="NewtDraftPlanner.closeModals()">닫기</button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(root);
  }

  /* ==================== UI SYNC & RENDERING ==================== */
  function autoResizeTextarea(ta) {
    if (!ta) return;
    ta.style.height = 'auto';
    const minMap = {
      location: 36,
      purpose: 92,
      goals: 132,
      content: 248,
      evaluation: 64,
      expectedEffect: 132,
    };
    const minH = minMap[ta.dataset.field] || 36;
    ta.style.height = Math.max(minH, ta.scrollHeight) + 'px';
  }

  function syncPlanFormFields() {
    const view = document.getElementById('view-draft');
    if (!view) return;
    view.querySelectorAll('[data-field]').forEach((el) => {
      const f = el.dataset.field;
      const val = planState[f] ?? '';
      if (document.activeElement !== el) {
        el.value = val;
      }
      if (el.tagName === 'TEXTAREA') autoResizeTextarea(el);
      const mirror = view.querySelector(`[data-mirror="${f}"]`);
      if (mirror) mirror.textContent = val || ' ';
    });

    const seqVal = document.getElementById('draftDocSeqValue');
    if (seqVal) seqVal.textContent = `-${String(options.docSeq || '01').trim() || '01'}`;
  }

  function syncSyncBadge() {
    const isManual = manualOverrides.title !== null || manualOverrides.bodyHtml !== null;
    const badge = document.getElementById('draftSyncBadge');
    const text = document.getElementById('draftSyncBadgeText');
    const restoreBtn = document.getElementById('draftRestoreAutoBtn');
    const modeBtn = document.getElementById('draftContentModeBtn');
    const banner = document.getElementById('draftSharedBanner');

    if (badge) badge.classList.toggle('manual', isManual);
    if (text) text.textContent = isManual ? '수동 수정됨' : '실시간 자동작성 중';
    if (restoreBtn) restoreBtn.classList.toggle('hidden', !isManual);
    if (modeBtn) modeBtn.textContent = options.contentMode === 'detail' ? '상세' : '요약';
    if (banner) banner.classList.toggle('hidden', !isSharedPreview);
  }

  function renderDraftDocument(forceAuto) {
    const model = buildInternalDraftModel(planState, orgSettings, options);

    const orgTitleEl = document.getElementById('draftOrgTitle');
    const recEl = document.getElementById('draftRecipient');
    const viaEl = document.getElementById('draftViaLine');
    const titleEl = document.getElementById('draftDocTitle');
    const bodyEl = document.getElementById('draftDocBody');

    if (orgTitleEl) orgTitleEl.textContent = model.orgName;
    if (recEl) recEl.textContent = model.recipient;
    if (viaEl) viaEl.textContent = model.via ? `(경유) ${model.via}` : '(경유)';

    if (titleEl && (forceAuto || manualOverrides.title === null)) {
      if (document.activeElement !== titleEl) {
        titleEl.textContent = forceAuto ? model.title : (manualOverrides.title ?? model.title);
      }
    } else if (titleEl && manualOverrides.title !== null && document.activeElement !== titleEl) {
      titleEl.textContent = manualOverrides.title;
    }

    if (bodyEl) {
      if (forceAuto || manualOverrides.bodyHtml === null) {
        if (document.activeElement !== bodyEl) {
          bodyEl.innerHTML = renderDraftBodyInnerHtml(model);
        }
      } else if (document.activeElement !== bodyEl) {
        bodyEl.innerHTML = manualOverrides.bodyHtml;
      }
    }

    const mgrEl = document.getElementById('draftFooterManager');
    const dLblEl = document.getElementById('draftFooterDirectorLabel');
    const dNameEl = document.getElementById('draftFooterDirectorName');
    const cLblEl = document.getElementById('draftFooterCeoLabel');
    const cNameEl = document.getElementById('draftFooterCeoName');
    const docNumEl = document.getElementById('draftFooterDocNum');
    const recvEl = document.getElementById('draftFooterRecvDate');
    const addrEl = document.getElementById('draftFooterAddress');
    const phoneEl = document.getElementById('draftFooterPhone');
    const emailEl = document.getElementById('draftFooterEmail');

    if (mgrEl) mgrEl.textContent = model.manager;
    if (dLblEl) dLblEl.textContent = model.directorLabel;
    if (dNameEl) dNameEl.textContent = model.directorName;
    if (cLblEl) cLblEl.textContent = model.ceoLabel;
    if (cNameEl) cNameEl.textContent = model.ceoName;
    if (docNumEl) docNumEl.textContent = model.docNum;
    if (recvEl) recvEl.textContent = model.recvDate;
    if (addrEl) addrEl.textContent = model.address;
    if (phoneEl) phoneEl.textContent = model.phone ? `담당자전화 ${model.phone}` : '';
    if (emailEl) emailEl.textContent = model.email ? `담당자이메일 ${model.email}` : '';

    // Update topbar title when in draft mode
    if (isDraftModeActive()) {
      const topTitle = document.getElementById('docTitleInput');
      if (topTitle && document.activeElement !== topTitle) {
        const cleanName = String(planState.programName || '내부기안').trim().replace(/[\\/:*?"<>|]/g, '_');
        topTitle.value = `${cleanName}_내부기안`;
      }
    }

    syncSyncBadge();
    requestAnimationFrame(fitDraftSheetScale);
  }

  function syncAllUI() {
    syncPlanFormFields();
    renderDraftDocument(false);
    updateMobileTabUI();
    requestAnimationFrame(fitDraftSheetScale);
  }

  function updateMobileTabUI() {
    const leftPane = document.getElementById('draftPaneLeft');
    const rightPane = document.getElementById('draftPaneRight');
    if (leftPane) leftPane.classList.toggle('active-mobile-pane', mobileActivePane === 'left');
    if (rightPane) rightPane.classList.toggle('active-mobile-pane', mobileActivePane === 'right');

    document.querySelectorAll('.draft-mobile-tab').forEach((btn) => {
      const active = btn.dataset.paneTab === mobileActivePane;
      btn.classList.toggle('active', active);
      btn.setAttribute('aria-selected', active ? 'true' : 'false');
    });
  }

  function fitDraftSheetScale() {
    const scrollEl = document.getElementById('draftRightScroll');
    const hostEl = document.getElementById('draftA4ScaleHost');
    const sheetEl = document.getElementById('draftA4Sheet');
    if (!scrollEl || !hostEl || !sheetEl) return;

    const canonicalW = 794;
    const style = window.getComputedStyle(scrollEl);
    const padX = (parseFloat(style.paddingLeft) || 0) + (parseFloat(style.paddingRight) || 0);
    const availW = scrollEl.clientWidth - padX - 4;
    if (availW <= 40) return;

    const fitScale = Math.min(1, availW / canonicalW);
    const extFactor = (externalZoomPct || 100) / 100;
    const targetScale = Math.max(0.32, Math.min(1.6, fitScale * userZoomFactor * extFactor));
    currentScale = targetScale;

    sheetEl.style.transform = `scale(${targetScale})`;
    const measuredH = Math.max(1123, sheetEl.scrollHeight);
    hostEl.style.width = `${Math.round(canonicalW * targetScale)}px`;
    hostEl.style.height = `${Math.round(measuredH * targetScale)}px`;

    const zoomLbl = document.getElementById('draftZoomLabel');
    if (zoomLbl) {
      zoomLbl.textContent = Math.abs(userZoomFactor - 1) < 0.02 && externalZoomPct === 100
        ? '맞춤'
        : `${Math.round(targetScale * 100)}%`;
    }
  }

  /* ==================== AUTO-NUMBERING & SMART EDITING ENGINE ==================== */
  function parseLineMarker(text) {
    const raw = String(text ?? '');
    let m;

    // 1. Arabic dot: "1. " or "1."
    if ((m = raw.match(/^(\s*)(\d+)\.(\s*)(.*)$/))) {
      const n = parseInt(m[2], 10);
      const prefix = `${m[1]}${m[2]}.${m[3]}`;
      return { type: 'numDot', indent: m[1], value: n, space: m[3], prefix, rest: m[4], nextPrefix: `${m[1]}${n + 1}.${m[3]}` };
    }
    // 2. Arabic paren: "1) " or "1)"
    if ((m = raw.match(/^(\s*)(\d+)\)(\s*)(.*)$/))) {
      const n = parseInt(m[2], 10);
      const prefix = `${m[1]}${m[2]})${m[3]}`;
      return { type: 'numParen', indent: m[1], value: n, space: m[3], prefix, rest: m[4], nextPrefix: `${m[1]}${n + 1})${m[3]}` };
    }
    // 3. Wrapped paren: "(1) " or "(1)"
    if ((m = raw.match(/^(\s*)\((\d+)\)(\s*)(.*)$/))) {
      const n = parseInt(m[2], 10);
      const prefix = `${m[1]}(${m[2]})${m[3]}`;
      return { type: 'wrapNum', indent: m[1], value: n, space: m[3], prefix, rest: m[4], nextPrefix: `${m[1]}(${n + 1})${m[3]}` };
    }
    // 4. Circled numbers ①–⑮ (U+2460–U+246E)
    if ((m = raw.match(/^(\s*)([\u2460-\u246E])(\s*)(.*)$/))) {
      const cp = m[2].charCodeAt(0);
      const nextSym = String.fromCharCode(cp < 0x246e ? cp + 1 : cp);
      const prefix = `${m[1]}${m[2]}${m[3]}`;
      return { type: 'circled', indent: m[1], value: cp - 0x245f, space: m[3], prefix, rest: m[4], nextPrefix: `${m[1]}${nextSym}${m[3]}` };
    }
    // 5. Hangul letter dot: "가. " or "가."
    if ((m = raw.match(/^(\s*)([가나다라마바사아자차카타파하])\.(\s*)(.*)$/))) {
      const idx = KOREAN_LETTERS.indexOf(m[2]);
      const nextCh = KOREAN_LETTERS[Math.min(KOREAN_LETTERS.length - 1, idx + 1)];
      const prefix = `${m[1]}${m[2]}.${m[3]}`;
      return { type: 'korDot', indent: m[1], value: idx, space: m[3], prefix, rest: m[4], nextPrefix: `${m[1]}${nextCh}.${m[3]}` };
    }
    // 6. Hangul letter paren: "가) " or "가)"
    if ((m = raw.match(/^(\s*)([가나다라마바사아자차카타파하])\)(\s*)(.*)$/))) {
      const idx = KOREAN_LETTERS.indexOf(m[2]);
      const nextCh = KOREAN_LETTERS[Math.min(KOREAN_LETTERS.length - 1, idx + 1)];
      const prefix = `${m[1]}${m[2]})${m[3]}`;
      return { type: 'korParen', indent: m[1], value: idx, space: m[3], prefix, rest: m[4], nextPrefix: `${m[1]}${nextCh})${m[3]}` };
    }
    // 7. Repeating bullets: ◎, •, ·, -
    if ((m = raw.match(/^(\s*)(◎|•|·|-)(\s*)(.*)$/))) {
      const prefix = `${m[1]}${m[2]}${m[3]}`;
      return { type: 'bullet', indent: m[1], value: m[2], space: m[3], prefix, rest: m[4], nextPrefix: prefix };
    }
    return null;
  }

  function findFirstTextNode(el) {
    if (!el) return null;
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    return walker.nextNode();
  }

  function renumberSublist(sublistEl) {
    if (!sublistEl) return;
    let idx = 0;
    Array.from(sublistEl.children).forEach((child) => {
      if (!child.classList.contains('draft-subitem')) return;
      const keyEl = child.querySelector('.draft-subitem-key');
      if (!keyEl) return;
      const letter = KOREAN_LETTERS[Math.min(KOREAN_LETTERS.length - 1, idx++)];
      const txt = keyEl.textContent || '';
      if (/^\s*[가나다라마바사아자차카타파하]\./.test(txt)) {
        keyEl.textContent = txt.replace(/^(\s*)[가나다라마바사아자차카타파하]\./, `$1${letter}.`);
      } else if (!txt.trim()) {
        keyEl.textContent = `${letter}.`;
      }
    });
  }

  function renumberTopLevelParas(bodyEl) {
    if (!bodyEl) return;
    let num = 1;
    Array.from(bodyEl.children).forEach((child) => {
      if (!child.classList.contains('draft-para')) return;
      const firstText = findFirstTextNode(child);
      if (!firstText || !firstText.nodeValue) return;
      const m = firstText.nodeValue.match(/^(\s*)(\d+)\.(\s*)/);
      if (!m) return;
      const updated = `${m[1]}${num++}.${m[3]}` + firstText.nodeValue.slice(m[0].length);
      if (firstText.nodeValue !== updated) {
        firstText.nodeValue = updated;
      }
    });
  }

  function getNextTopParaNumber(bodyEl) {
    if (!bodyEl) return 1;
    let count = 0;
    Array.from(bodyEl.children).forEach((child) => {
      if (!child.classList.contains('draft-para')) return;
      if (/^\s*\d+\.\s*/.test(child.textContent || '')) count += 1;
    });
    return count + 1;
  }

  function placeCaret(node, offset) {
    if (!node) return;
    const sel = window.getSelection();
    if (!sel) return;
    const range = document.createRange();
    try {
      if (node.nodeType === Node.TEXT_NODE) {
        const clamped = Math.max(0, Math.min(offset, node.nodeValue.length));
        range.setStart(node, clamped);
      } else {
        const clamped = Math.max(0, Math.min(offset, node.childNodes.length));
        range.setStart(node, clamped);
      }
      range.collapse(true);
      sel.removeAllRanges();
      sel.addRange(range);
    } catch (_) {}
  }

  function setCaretAtEnd(el) {
    if (!el) return;
    const sel = window.getSelection();
    if (!sel) return;
    const range = document.createRange();
    try {
      range.selectNodeContents(el);
      range.collapse(false);
      sel.removeAllRanges();
      sel.addRange(range);
    } catch (_) {}
  }

  function commitManualBodyEdit() {
    const bodyEl = document.getElementById('draftDocBody');
    if (!bodyEl) return;
    manualOverrides.bodyHtml = bodyEl.innerHTML;
    syncSyncBadge();
    requestAnimationFrame(fitDraftSheetScale);
    schedulePersist();
  }

  function handleDraftBodyKeydown(e) {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.shiftKey || e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.key !== 'Enter' && e.key !== 'Backspace') return;

    const bodyEl = document.getElementById('draftDocBody');
    const sel = window.getSelection();
    if (!bodyEl || !sel || !sel.rangeCount) return;

    const selRange = sel.getRangeAt(0);
    const startNode = selRange.startContainer;
    if (!bodyEl.contains(startNode)) return;
    const startEl = startNode.nodeType === Node.ELEMENT_NODE ? startNode : startNode.parentElement;
    if (!startEl) return;

    // Branch A: Inside .draft-subitem (within .draft-sublist)
    const subitem = startEl.closest('.draft-subitem');
    if (subitem && bodyEl.contains(subitem)) {
      const sublist = subitem.closest('.draft-sublist');
      const keyEl = subitem.querySelector('.draft-subitem-key');
      const valEl = subitem.querySelector('.draft-subitem-val');
      const keyText = (keyEl?.textContent || '').trim();
      const valText = (valEl?.textContent || '').replace(/\u200B/g, '').trim();
      const isEmptySubitem = valText === '' && /^[가나다라마바사아자차카타파하]\.\s*$/.test(keyText);

      if (e.key === 'Enter') {
        e.preventDefault();
        if (isEmptySubitem) {
          // Exit list into next numbered top-level paragraph
          subitem.remove();
          renumberSublist(sublist);
          const nextNum = getNextTopParaNumber(bodyEl);
          const newP = document.createElement('p');
          newP.className = 'draft-para';
          newP.appendChild(document.createTextNode(`${nextNum}.\u00A0`));
          if (sublist && sublist.parentNode === bodyEl) {
            bodyEl.insertBefore(newP, sublist.nextSibling);
          } else {
            bodyEl.appendChild(newP);
          }
          renumberTopLevelParas(bodyEl);
          const targetTxt = findFirstTextNode(newP);
          if (targetTxt) placeCaret(targetTxt, targetTxt.nodeValue.length);
          else placeCaret(newP, 0);
          commitManualBodyEdit();
          return;
        }

        // Insert new .draft-subitem immediately after current
        let tailFrag = null;
        if (valEl && valEl.contains(selRange.startContainer)) {
          if (!selRange.collapsed) selRange.deleteContents();
          const tailRange = document.createRange();
          tailRange.setStart(selRange.startContainer, selRange.startOffset);
          tailRange.setEnd(valEl, valEl.childNodes.length);
          tailFrag = tailRange.extractContents();
        }
        const newSub = document.createElement('div');
        newSub.className = 'draft-subitem';
        const newKey = document.createElement('div');
        newKey.className = 'draft-subitem-key';
        newKey.textContent = '가.';
        const newVal = document.createElement('div');
        newVal.className = 'draft-subitem-val';
        if (tailFrag && tailFrag.childNodes.length > 0) {
          newVal.appendChild(tailFrag);
        }
        if (!newVal.firstChild) {
          newVal.appendChild(document.createTextNode(''));
        }
        newSub.appendChild(newKey);
        newSub.appendChild(newVal);

        if (sublist) {
          sublist.insertBefore(newSub, subitem.nextSibling);
          renumberSublist(sublist);
        } else {
          subitem.parentNode.insertBefore(newSub, subitem.nextSibling);
        }
        const caretTarget = findFirstTextNode(newVal) || newVal;
        placeCaret(caretTarget, 0);
        commitManualBodyEdit();
        return;
      }

      if (e.key === 'Backspace' && selRange.collapsed && isEmptySubitem && valEl && valEl.contains(selRange.startContainer) && selRange.startOffset === 0) {
        e.preventDefault();
        const prev = subitem.previousElementSibling;
        const fallbackPrev = sublist ? sublist.previousElementSibling : null;
        subitem.remove();
        renumberSublist(sublist);
        if (prev && prev.classList.contains('draft-subitem')) {
          setCaretAtEnd(prev.querySelector('.draft-subitem-val') || prev);
        } else if (fallbackPrev) {
          setCaretAtEnd(fallbackPrev);
        } else {
          placeCaret(bodyEl, 0);
        }
        commitManualBodyEdit();
        return;
      }
      return;
    }

    // Branch B: Direct block child of #draftDocBody (.draft-para / p / div)
    let block = startEl;
    while (block && block.parentNode !== bodyEl) {
      block = block.parentElement;
    }
    if (!block || block === bodyEl) return;
    if (block.classList.contains('draft-below-heading') || block.classList.contains('draft-sublist')) return;

    const marker = parseLineMarker(block.textContent || '');
    if (!marker) return;

    if (e.key === 'Enter') {
      if (marker.rest.trim() === '') {
        e.preventDefault();
        block.innerHTML = '<br>';
        renumberTopLevelParas(bodyEl);
        placeCaret(block, 0);
        commitManualBodyEdit();
        return;
      }

      e.preventDefault();
      if (!selRange.collapsed) selRange.deleteContents();
      const tailRange = document.createRange();
      tailRange.setStart(selRange.startContainer, selRange.startOffset);
      tailRange.setEnd(block, block.childNodes.length);
      const tailFrag = tailRange.extractContents();
      if (!block.textContent && !block.querySelector('br')) {
        block.innerHTML = '<br>';
      }

      const hasTail = !!(tailFrag && tailFrag.childNodes.length > 0 && tailFrag.textContent.length > 0);
      const safePrefix = hasTail ? marker.nextPrefix : marker.nextPrefix.replace(/ $/, '\u00A0');
      const newP = document.createElement('p');
      newP.className = 'draft-para';
      newP.appendChild(document.createTextNode(safePrefix));
      if (tailFrag && tailFrag.childNodes.length > 0) {
        newP.appendChild(tailFrag);
      }
      bodyEl.insertBefore(newP, block.nextSibling);

      if (marker.type === 'numDot') {
        renumberTopLevelParas(bodyEl);
      }
      const firstTxt = findFirstTextNode(newP);
      if (firstTxt) {
        const afterMarker = parseLineMarker(firstTxt.nodeValue || '');
        placeCaret(firstTxt, afterMarker ? afterMarker.prefix.length : marker.nextPrefix.length);
      } else {
        setCaretAtEnd(newP);
      }
      commitManualBodyEdit();
      return;
    }

    if (e.key === 'Backspace' && selRange.collapsed && marker.rest.trim() === '') {
      const preRange = document.createRange();
      preRange.setStart(block, 0);
      preRange.setEnd(selRange.startContainer, selRange.startOffset);
      if (preRange.toString().length <= marker.prefix.length) {
        e.preventDefault();
        const prev = block.previousElementSibling;
        block.remove();
        renumberTopLevelParas(bodyEl);
        if (prev) setCaretAtEnd(prev);
        else placeCaret(bodyEl, 0);
        commitManualBodyEdit();
      }
    }
  }

  function handleTextareaAutoNumberKeydown(e) {
    if (e.key !== 'Enter' || e.shiftKey || e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.isComposing || e.keyCode === 229) return;
    const el = e.currentTarget;
    if (!el || el.tagName !== 'TEXTAREA') return;

    const start = el.selectionStart ?? 0;
    const end = el.selectionEnd ?? start;
    const val = el.value;
    const lineStart = val.lastIndexOf('\n', start - 1) + 1;
    const lineBeforeCaret = val.slice(lineStart, start);
    const marker = parseLineMarker(lineBeforeCaret);
    if (!marker) return;

    const nextNl = val.indexOf('\n', end);
    const lineEnd = nextNl === -1 ? val.length : nextNl;
    const restAfterCaret = val.slice(end, lineEnd);

    if (marker.rest.trim() === '' && restAfterCaret.trim() === '') {
      e.preventDefault();
      el.value = val.slice(0, lineStart) + val.slice(lineEnd);
      el.setSelectionRange(lineStart, lineStart);
      el.dispatchEvent(new Event('input', { bubbles: true }));
      return;
    }

    e.preventDefault();
    const insertion = `\n${marker.nextPrefix}`;
    el.value = val.slice(0, start) + insertion + val.slice(end);
    const nextPos = start + insertion.length;
    el.setSelectionRange(nextPos, nextPos);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  }

  /* ==================== EVENT WIRING ==================== */
  function bindEvents() {
    const view = document.getElementById('view-draft');
    if (!view) return;

    const autoNumFields = new Set(['purpose', 'goals', 'content', 'expectedEffect']);
    view.querySelectorAll('[data-field]').forEach((el) => {
      el.addEventListener('focus', () => {
        lastFocusedPlanField = el.dataset.field;
      });
      if (el.tagName === 'TEXTAREA' && autoNumFields.has(el.dataset.field)) {
        el.addEventListener('keydown', handleTextareaAutoNumberKeydown);
      }
      el.addEventListener('input', () => {
        const f = el.dataset.field;
        planState[f] = el.value;
        if (f === 'planDate' && !activeDocId && !docSeqManuallySet) {
          options.docSeq = computeNextDocSeqForDate(planState.planDate, null);
          syncPlanFormFields();
        }
        if (el.tagName === 'TEXTAREA') autoResizeTextarea(el);
        const mirror = view.querySelector(`[data-mirror="${f}"]`);
        if (mirror) mirror.textContent = el.value || ' ';
        renderDraftDocument(false);
        schedulePersist();
      });
    });

    const titleEl = document.getElementById('draftDocTitle');
    if (titleEl) {
      titleEl.addEventListener('keydown', (e) => {
        if (e.isComposing || e.keyCode === 229) return;
        if (e.key === 'Enter') {
          e.preventDefault();
          const bodyEl = document.getElementById('draftDocBody');
          if (bodyEl) bodyEl.focus();
        }
      });
      titleEl.addEventListener('input', () => {
        manualOverrides.title = titleEl.textContent;
        syncSyncBadge();
        schedulePersist();
      });
    }

    const bodyEl = document.getElementById('draftDocBody');
    if (bodyEl) {
      bodyEl.addEventListener('keydown', handleDraftBodyKeydown);
      bodyEl.addEventListener('input', () => {
        commitManualBodyEdit();
      });
    }

    // Escape closes modals
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        closeModals();
      }
    });

    window.addEventListener('beforeprint', () => {
      if (isDraftModeActive() && !document.body.dataset.printTarget) {
        syncPlanFormFields();
        document.body.dataset.printTarget = 'draft-both';
      }
    });

    window.addEventListener('afterprint', () => {
      delete document.body.dataset.printTarget;
      requestAnimationFrame(fitDraftSheetScale);
    });

    window.addEventListener('resize', () => {
      if (isDraftModeActive()) {
        requestAnimationFrame(fitDraftSheetScale);
      }
    });

    window.addEventListener('hashchange', () => {
      tryLoadFromUrlHash();
    });

    const scrollEl = document.getElementById('draftRightScroll');
    if (scrollEl && typeof ResizeObserver !== 'undefined') {
      resizeObserver = new ResizeObserver(() => {
        if (isDraftModeActive()) {
          requestAnimationFrame(fitDraftSheetScale);
        }
      });
      resizeObserver.observe(scrollEl);
    }
    if (scrollEl && window.OfficePinchZoom && typeof window.OfficePinchZoom._bindContainer === 'function') {
      window.OfficePinchZoom._bindContainer(scrollEl);
    }
  }

  /* ==================== EXPORT HTML BUILDERS (Word / HWP Compatible) ==================== */
  function buildPlanExportHtml() {
    const p = planState;
    const cellBorder = 'border:1px solid #000;';
    const labelStyle = `${cellBorder}background:#e5e5e5;color:#000;font-size:10pt;font-weight:normal;text-align:center;padding:6px 8px;vertical-align:middle;`;
    const valStyle = `${cellBorder}background:#fff;color:#000;font-size:10pt;line-height:1.55;padding:6px 8px;vertical-align:middle;`;
    const valTopStyle = `${cellBorder}background:#fff;color:#000;font-size:10pt;line-height:1.55;padding:8px 8px;vertical-align:top;white-space:pre-wrap;`;

    return `
      <div class="word-table-scroll" data-cols="4">
      <table class="docx-tbl docx-tbl-wide" style="--docx-tbl-min-w:620px;width:100%;border-collapse:collapse;table-layout:fixed;border:1.5px solid #000;font-family:'Malgun Gothic','맑은 고딕',sans-serif;">
        <colgroup>
          <col style="width:16%" /><col style="width:41.5%" /><col style="width:14%" /><col style="width:28.5%" />
        </colgroup>
        <tr>
          <th colspan="4" style="${cellBorder}background:#e5e5e5;color:#000;font-size:14pt;font-weight:normal;text-align:center;padding:8px;">프로그램 계획서</th>
        </tr>
        <tr>
          <th style="${labelStyle}">프 로 그 램 명</th>
          <td colspan="3" style="${valStyle}">${esc(p.programName)}</td>
        </tr>
        <tr>
          <th style="${labelStyle}">제 &nbsp;&nbsp;&nbsp; 목</th>
          <td colspan="3" style="${valStyle}">${esc(p.title)}</td>
        </tr>
        <tr>
          <th style="${labelStyle}">일 &nbsp;&nbsp;&nbsp; 시</th>
          <td style="${valStyle}">${esc(p.dateTime)}</td>
          <th style="${labelStyle}">담 당 자</th>
          <td style="${valStyle}">${esc(p.manager)}</td>
        </tr>
        <tr>
          <th style="${labelStyle}">장 &nbsp;&nbsp;&nbsp; 소</th>
          <td style="${valStyle}">${esc(p.location)}</td>
          <th style="${labelStyle}">대 &nbsp;&nbsp; 상</th>
          <td style="${valStyle}">${esc(p.target)}</td>
        </tr>
        <tr>
          <th style="${labelStyle}">진행자 (주최)</th>
          <td style="${valStyle}">${esc(p.host)}</td>
          <th style="${labelStyle}">준 비 물</th>
          <td style="${valStyle}">${esc(p.supplies)}</td>
        </tr>
        <tr>
          <th style="${labelStyle}">계 획 일 자</th>
          <td colspan="3" style="${valStyle}">${esc(p.planDate)}</td>
        </tr>
        <tr>
          <th style="${labelStyle}">목 &nbsp;&nbsp;&nbsp; 적</th>
          <td colspan="3" style="${valTopStyle};height:72pt;">${esc(p.purpose).replace(/\n/g, '<br/>')}</td>
        </tr>
        <tr>
          <th style="${labelStyle}">목 &nbsp;&nbsp;&nbsp; 표</th>
          <td colspan="3" style="${valTopStyle};height:100pt;">${esc(p.goals).replace(/\n/g, '<br/>')}</td>
        </tr>
        <tr>
          <th style="${labelStyle}">프로그램 내용</th>
          <td colspan="3" style="${valTopStyle};height:185pt;">${esc(p.content).replace(/\n/g, '<br/>')}</td>
        </tr>
        <tr>
          <th style="${labelStyle}">평 가 방 법</th>
          <td colspan="3" style="${valTopStyle};height:48pt;">${esc(p.evaluation).replace(/\n/g, '<br/>')}</td>
        </tr>
        <tr>
          <th style="${labelStyle}">기 대 효 과</th>
          <td colspan="3" style="${valTopStyle};height:100pt;">${esc(p.expectedEffect).replace(/\n/g, '<br/>')}</td>
        </tr>
      </table>
      </div>
    `;
  }

  function serializeManualBodyForWord(rawHtml) {
    const wrapper = document.createElement('div');
    wrapper.innerHTML = String(rawHtml || '').replace(/\u200B/g, '');
    wrapper.querySelectorAll('script, style').forEach((n) => n.remove());

    const parts = [];
    Array.from(wrapper.childNodes).forEach((node) => {
      if (node.nodeType === Node.TEXT_NODE) {
        const txt = (node.nodeValue || '').trim();
        if (txt) {
          parts.push(`<p class="docx-p" style="margin:0 0 6pt 0;line-height:1.8;">${esc(txt)}</p>`);
        }
        return;
      }
      if (node.nodeType !== Node.ELEMENT_NODE) return;
      const el = node;
      if (el.classList.contains('draft-para')) {
        parts.push(`<p class="docx-p draft-para" style="margin:0 0 6pt 0;padding-left:14pt;text-indent:-14pt;line-height:1.8;">${el.innerHTML}</p>`);
      } else if (el.classList.contains('draft-below-heading')) {
        parts.push(`<p class="docx-p draft-below-heading" style="text-align:center;margin:20pt 0 18pt 0;letter-spacing:6pt;font-size:10.5pt;">${el.innerHTML}</p>`);
      } else if (el.classList.contains('draft-sublist')) {
        const rows = [];
        Array.from(el.children).forEach((item) => {
          if (!item.classList || !item.classList.contains('draft-subitem')) return;
          const keyEl = item.querySelector('.draft-subitem-key');
          const valEl = item.querySelector('.draft-subitem-val');
          const keyHtml = keyEl ? keyEl.innerHTML : '';
          let valHtml = '';
          if (valEl) {
            const detailLines = valEl.querySelectorAll('.draft-subitem-detail-line');
            if (detailLines.length > 0) {
              valHtml = Array.from(detailLines).map((ln) => ln.innerHTML).join('<br/>');
            } else {
              valHtml = valEl.innerHTML;
            }
          }
          rows.push(
            `<tr>` +
            `<td style="border:none;vertical-align:top;white-space:nowrap;padding:2px 6px 2px 0;font-size:10.5pt;">${keyHtml}</td>` +
            `<td style="border:none;vertical-align:top;padding:2px 0;font-size:10.5pt;line-height:1.7;">${valHtml}</td>` +
            `</tr>`
          );
        });
        if (rows.length > 0) {
          parts.push(
            `<table class="docx-tbl docx-tbl-card" style="border-collapse:collapse;width:auto;margin:0 0 20pt 14pt;font-family:'Malgun Gothic','맑은 고딕',sans-serif;"><tbody>${rows.join('')}</tbody></table>`
          );
        }
      } else if (el.classList.contains('draft-attachment-line')) {
        parts.push(`<p class="docx-p draft-attachment-line" style="margin:14pt 0 0 0;font-size:10.5pt;">${el.innerHTML}</p>`);
      } else if (el.tagName === 'TABLE') {
        parts.push(el.outerHTML);
      } else {
        const inner = el.innerHTML || '';
        if (inner.trim()) {
          parts.push(`<p class="docx-p" style="margin:0 0 6pt 0;line-height:1.8;">${inner}</p>`);
        }
      }
    });
    return parts.join('');
  }

  function buildDraftExportHtml() {
    const model = buildInternalDraftModel(planState, orgSettings, options);
    const activeTitle = manualOverrides.title !== null ? manualOverrides.title : model.title;
    const tdNone = 'border:none;';
    const subRowsHtml = model.subItems
      .map((it) => {
        const valContent = it.detailLines && it.detailLines.length
          ? it.detailLines.map((ln) => esc(ln)).join('<br/>')
          : esc(it.value);
        return (
          `<tr>` +
          `<td style="${tdNone}vertical-align:top;white-space:nowrap;padding:2px 6px 2px 0;font-size:10.5pt;">${esc(it.letter)}. ${esc(it.label)}:</td>` +
          `<td style="${tdNone}vertical-align:top;padding:2px 0;font-size:10.5pt;line-height:1.7;">${valContent}</td>` +
          `</tr>`
        );
      })
      .join('');

    const bodyContent = manualOverrides.bodyHtml !== null
      ? serializeManualBodyForWord(manualOverrides.bodyHtml)
      : (
        `<p class="docx-p draft-para" style="margin:0 0 6pt 0;padding-left:14pt;text-indent:-14pt;line-height:1.8;">${esc(model.para1)}</p>` +
        `<p class="docx-p draft-para" style="margin:0 0 6pt 0;padding-left:14pt;text-indent:-14pt;line-height:1.8;">${esc(model.para2)}</p>` +
        `<p class="docx-p draft-below-heading" style="text-align:center;margin:20pt 0 18pt 0;letter-spacing:6pt;font-size:10.5pt;">- 아 래 -</p>` +
        `<table class="docx-tbl docx-tbl-card" style="border-collapse:collapse;width:auto;margin:0 0 20pt 14pt;font-family:'Malgun Gothic','맑은 고딕',sans-serif;"><tbody>${subRowsHtml}</tbody></table>` +
        (model.attachmentLine ? `<p class="docx-p draft-attachment-line" style="margin:14pt 0 0 0;font-size:10.5pt;">${esc(model.attachmentLine)}</p>` : '')
      );

    return `
      <div style="font-family:'Malgun Gothic','맑은 고딕',sans-serif;color:#000;font-size:10.5pt;">
        <h2 class="docx-p" style="text-align:center;font-size:17pt;font-weight:bold;color:#000;border:none;padding:0;margin:10pt 0 26pt 0;">${esc(model.orgName)}</h2>
        <table class="docx-tbl docx-tbl-card" style="border-collapse:collapse;width:100%;margin-bottom:8pt;font-size:11pt;line-height:1.7;">
          <tbody>
            <tr><td style="${tdNone}width:52pt;padding:2px 0;">수신인</td><td style="${tdNone}padding:2px 0;">: ${esc(model.recipient)}</td></tr>
            <tr><td colspan="2" style="${tdNone}padding:2px 0;">${model.via ? `(경유) ${esc(model.via)}` : '(경유)'}</td></tr>
            <tr><td style="${tdNone}vertical-align:top;padding:2px 0;">제 &nbsp; 목</td><td style="${tdNone}padding:2px 0;">: ${esc(activeTitle)}</td></tr>
          </tbody>
        </table>
        <div style="border-top:4.5pt solid #4c4c4c;margin:6pt 0 14pt 0;height:0;line-height:0;font-size:0;">&nbsp;</div>
        <div style="min-height:420pt;">${bodyContent}</div>
        <div style="border-top:4.5pt solid #4c4c4c;margin:28pt 0 10pt 0;height:0;line-height:0;font-size:0;">&nbsp;</div>
        <table class="docx-tbl docx-tbl-card" style="width:100%;border-collapse:collapse;font-size:10.5pt;margin-bottom:16pt;">
          <tbody>
            <tr>
              <td style="${tdNone}width:33%;text-align:left;padding:2px 0;">담당 &nbsp;&nbsp;&nbsp;&nbsp; ${esc(model.manager)}</td>
              <td style="${tdNone}width:34%;text-align:center;padding:2px 0;">${esc(model.directorLabel)} &nbsp;&nbsp;&nbsp;&nbsp; ${esc(model.directorName)}</td>
              <td style="${tdNone}width:33%;text-align:right;padding:2px 0;">${esc(model.ceoLabel)} &nbsp;&nbsp;&nbsp;&nbsp; ${esc(model.ceoName)}</td>
            </tr>
          </tbody>
        </table>
        <table class="docx-tbl docx-tbl-card" style="width:100%;border-collapse:collapse;font-size:9.5pt;line-height:1.75;">
          <tbody>
            <tr>
              <td style="${tdNone}width:54%;padding:1px 0;">시행 &nbsp; ${esc(model.docNum)}</td>
              <td style="${tdNone}width:46%;padding:1px 0;">접수 &nbsp; ${esc(model.recvDate)}</td>
            </tr>
            <tr><td colspan="2" style="${tdNone}padding:1px 0;">${esc(model.address)}</td></tr>
            <tr>
              <td style="${tdNone}padding:1px 0;">${model.phone ? `담당자전화 ${esc(model.phone)}` : ''}</td>
              <td style="${tdNone}padding:1px 0;">${model.email ? `담당자이메일 ${esc(model.email)}` : ''}</td>
            </tr>
          </tbody>
        </table>
      </div>
    `;
  }

  function buildExportDocumentBody(which) {
    if (which === 'plan') return buildPlanExportHtml();
    if (which === 'draft') return buildDraftExportHtml();
    return `${buildPlanExportHtml()}<br clear="all" style="page-break-before:always;" />${buildDraftExportHtml()}`;
  }

  /* ==================== PUBLIC ACTIONS ==================== */
  function init() {
    if (initialized) return;
    const host = document.getElementById('view-draft');
    if (!host) return;
    loadStateFromStorage();
    host.innerHTML = buildViewMarkup();
    buildModalsMarkup();
    bindEvents();
    initialized = true;

    tryLoadFromUrlHash().then(() => {
      syncAllUI();
    });
  }

  function onEnterMode() {
    if (!initialized) init();
    syncAllUI();
    requestAnimationFrame(() => {
      fitDraftSheetScale();
      setTimeout(fitDraftSheetScale, 120);
    });
  }

  function switchMobilePane(pane) {
    mobileActivePane = pane === 'right' ? 'right' : 'left';
    updateMobileTabUI();
    if (mobileActivePane === 'right') {
      requestAnimationFrame(() => {
        fitDraftSheetScale();
        setTimeout(fitDraftSheetScale, 80);
      });
    } else {
      const view = document.getElementById('view-draft');
      if (view) view.querySelectorAll('textarea.plan-textarea').forEach(autoResizeTextarea);
    }
  }

  function adjustZoom(delta) {
    userZoomFactor = Math.max(0.6, Math.min(2.2, Number((userZoomFactor + delta).toFixed(2))));
    fitDraftSheetScale();
  }

  function resetZoom() {
    userZoomFactor = 1.0;
    externalZoomPct = 100;
    fitDraftSheetScale();
  }

  function setExternalZoom(pct) {
    externalZoomPct = Math.max(40, Math.min(200, Number(pct) || 100));
    fitDraftSheetScale();
  }

  function loadSample() {
    if (!confirm('크리스마스 기념 특별 행사 예시 양식을 불러올까요?\n(현재 입력 내용은 예시로 교체됩니다)')) return;
    if (isSharedPreview) {
      isSharedPreview = false;
      savedLocalSnapshot = null;
      try { history.replaceState(null, '', window.location.pathname + window.location.search); } catch (_) {}
    }
    planState = Object.assign({}, SAMPLE_CHRISTMAS_DRAFT);
    manualOverrides = { title: null, bodyHtml: null };
    activeDocId = null;
    syncAllUI();
    persistCurrentState();
    toast('크리스마스 행사 예시가 적용되었습니다.');
  }

  function createBlankDraft(askConfirm) {
    if (askConfirm && !confirm('현재 작성 중인 내용을 비우고 새 프로그램 계획서를 시작할까요?')) return;
    if (isSharedPreview) {
      isSharedPreview = false;
      savedLocalSnapshot = null;
      try { history.replaceState(null, '', window.location.pathname + window.location.search); } catch (_) {}
    }
    planState = {
      programName: '',
      title: '',
      dateTime: '',
      manager: orgSettings.defaultManager || '임선민',
      location: '',
      target: '공동생활가정 아동',
      host: orgSettings.directorName || '이광자',
      supplies: '',
      planDate: getTodayISO(),
      purpose: '',
      goals: '',
      content: '',
      evaluation: '실시 유무',
      expectedEffect: '',
    };
    manualOverrides = { title: null, bodyHtml: null };
    activeDocId = null;
    docSeqManuallySet = false;
    options.docSeq = computeNextDocSeqForDate(planState.planDate, null);
    syncAllUI();
    persistCurrentState();
    toast('새 프로그램 계획서가 준비되었습니다.');
  }

  function restoreAutoDraft() {
    manualOverrides = { title: null, bodyHtml: null };
    renderDraftDocument(true);
    persistCurrentState();
    toast('계획서 기반 자동작성으로 복원되었습니다.');
  }

  function toggleContentMode() {
    options.contentMode = options.contentMode === 'detail' ? 'summary' : 'detail';
    renderDraftDocument(false);
    persistCurrentState();
    toast(options.contentMode === 'detail' ? '주요 내용: 상세 보기' : '주요 내용: 요약 보기');
  }

  function toggleAttachment() {
    options.includeAttachment = !options.includeAttachment;
    renderDraftDocument(false);
    persistCurrentState();
    toast(options.includeAttachment ? '붙임 문구 포함됨' : '붙임 문구 제외됨');
  }

  function openDatePicker(field) {
    const id = field === 'planDate' ? 'planDatePickerPlanDate' : 'planDatePickerDateTime';
    const picker = document.getElementById(id);
    if (!picker) return;
    if (/^\d{4}-\d{2}-\d{2}$/.test(planState[field] || '')) {
      picker.value = planState[field];
    }
    if (typeof picker.showPicker === 'function') {
      try { picker.showPicker(); return; } catch (_) {}
    }
    picker.click();
  }

  function applyPickedDate(field, isoVal) {
    if (!isoVal) return;
    if (field === 'dateTime') {
      planState.dateTime = isoVal.replace(/-/g, '.');
    } else {
      planState[field] = isoVal;
      if (field === 'planDate' && !activeDocId && !docSeqManuallySet) {
        options.docSeq = computeNextDocSeqForDate(planState.planDate, null);
      }
    }
    syncPlanFormFields();
    renderDraftDocument(false);
    persistCurrentState();
  }

  function insertSymbolAtCursor(text) {
    const view = document.getElementById('view-draft');
    if (!view) return;
    const target = view.querySelector(`[data-field="${lastFocusedPlanField}"]`) || view.querySelector('[data-field="content"]');
    if (!target) return;
    target.focus();
    const start = target.selectionStart ?? target.value.length;
    const end = target.selectionEnd ?? target.value.length;
    target.value = target.value.slice(0, start) + text + target.value.slice(end);
    const pos = start + text.length;
    target.setSelectionRange(pos, pos);
    target.dispatchEvent(new Event('input', { bubbles: true }));
  }

  function print(which) {
    const target = which === 'plan-only' || which === 'draft-only' ? which : 'draft-both';
    // Make sure print mirrors have fresh text
    syncPlanFormFields();
    document.body.dataset.printTarget = target;
    window.print();
    setTimeout(() => {
      delete document.body.dataset.printTarget;
    }, 1000);
  }

  function exportDoc(which) {
    const bodyHtml = buildExportDocumentBody(which || 'both');
    const html =
      `\uFEFF<html xmlns:o='urn:schemas-microsoft-com:office:office' ` +
      `xmlns:w='urn:schemas-microsoft-com:office:word' ` +
      `xmlns='http://www.w3.org/TR/REC-html40'>` +
      `<head><meta charset='utf-8'>` +
      `<style>` +
      `@page { size: 210mm 297mm; margin: 18mm 18mm 16mm 18mm; }` +
      `body { font-family: 'Malgun Gothic', '맑은 고딕', sans-serif; color: #000; font-size: 10.5pt; }` +
      `.word-table-scroll { width: 100%; margin: 0; }` +
      `table.docx-tbl { border-collapse: collapse; }` +
      `table.docx-tbl td, table.docx-tbl th { border: none; }` +
      `.docx-p { margin: 0 0 6pt 0; }` +
      `.draft-para { margin: 0 0 6pt 0; padding-left: 14pt; text-indent: -14pt; line-height: 1.8; }` +
      `.draft-below-heading { text-align: center; margin: 20pt 0 18pt 0; letter-spacing: 6pt; font-size: 10.5pt; }` +
      `.draft-sublist { margin: 0 0 20pt 8pt; }` +
      `.draft-subitem { margin: 0 0 4pt 0; line-height: 1.75; font-size: 10.5pt; }` +
      `.draft-subitem-key { display: inline; font-weight: normal; margin-right: 4pt; }` +
      `.draft-subitem-val { display: inline; }` +
      `.draft-subitem-detail-line { display: block; margin-left: 14pt; }` +
      `.draft-attachment-line { margin: 14pt 0 0 0; font-size: 10.5pt; }` +
      `</style></head><body>${bodyHtml}</body></html>`;

    const suffixMap = { plan: '계획서', draft: '내부기안', both: '계획서_내부기안' };
    const cleanBase = String(planState.programName || '프로그램').trim().replace(/[\\/:*?"<>|]/g, '_');
    const fileName = `${cleanBase}_${suffixMap[which] || '계획서_내부기안'}.doc`;
    const blob = new Blob([html], { type: 'application/msword;charset=utf-8' });
    if (typeof window.triggerBlobDownload === 'function') {
      window.triggerBlobDownload(blob, fileName);
    } else {
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = fileName;
      a.click();
    }
    toast(`'${fileName}' 저장 완료!`);
  }

  async function copyRichHtml(which) {
    const html = buildExportDocumentBody(which || 'draft');
    const tmp = document.createElement('div');
    tmp.innerHTML = html;
    const plain = tmp.innerText || tmp.textContent || '';

    try {
      if (navigator.clipboard && typeof ClipboardItem !== 'undefined') {
        await navigator.clipboard.write([
          new ClipboardItem({
            'text/html': new Blob([html], { type: 'text/html' }),
            'text/plain': new Blob([plain], { type: 'text/plain' }),
          }),
        ]);
        toast('서식 포함 복사 완료! 한글(HWP)·워드에 붙여넣기 하세요.');
        return;
      }
    } catch (_) {}

    // Fallback copy via offscreen selection
    tmp.style.position = 'fixed';
    tmp.style.left = '-9999px';
    tmp.style.background = '#fff';
    document.body.appendChild(tmp);
    const range = document.createRange();
    range.selectNodeContents(tmp);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
    try {
      document.execCommand('copy');
      toast('복사 완료! 한글(HWP)·워드에 붙여넣기 하세요.');
    } catch (_) {
      toast('복사 권한이 없어 실패했습니다.');
    }
    sel.removeAllRanges();
    document.body.removeChild(tmp);
  }

  function openInNewtWord(which) {
    const editor = document.getElementById('wordPageEditor');
    if (!editor) return;
    editor.innerHTML = buildExportDocumentBody(which || 'both');
    const cleanBase = String(planState.programName || '프로그램').trim().replace(/[\\/:*?"<>|]/g, '_');
    const fullTitle = `${cleanBase}_내부기안`;
    const titleEl = document.getElementById('docTitleInput');
    if (titleEl) titleEl.value = fullTitle;
    try {
      localStorage.setItem('newt_office_doc_title_v3', fullTitle);
    } catch (_) {}
    if (typeof window.saveWordState === 'function') window.saveWordState();
    if (typeof window.updateWordCounters === 'function') window.updateWordCounters();
    if (typeof window.switchOfficeMode === 'function') window.switchOfficeMode('word');
    if (typeof window.setWorkspaceZoom === 'function') window.setWorkspaceZoom(100);
    const sc = document.getElementById('wordScrollContainer');
    if (sc) {
      sc.scrollTop = 0;
      sc.scrollLeft = 0;
    }
    toast('NewtOffice Word 탭으로 보냈습니다.');
  }

  /* ==================== LIBRARY CRUD & JSON BACKUP ==================== */
  function saveToLibrary(forceRefreshModal) {
    const list = readLibrary();
    const label = String(planState.programName || planState.title || '제목 없는 계획서').trim();
    const now = new Date().toISOString();
    const record = {
      id: activeDocId || `draft_${Date.now()}`,
      name: label,
      plan: Object.assign({}, planState),
      options: Object.assign({}, options),
      manualOverrides: Object.assign({}, manualOverrides),
      updatedAt: now,
    };
    const idx = list.findIndex((it) => it.id === record.id);
    if (idx >= 0) {
      list[idx] = record;
    } else {
      list.unshift(record);
    }
    activeDocId = record.id;
    writeLibrary(list);
    persistCurrentState();
    toast(`'${label}' 문서함에 저장됨`);
    if (forceRefreshModal) renderLibraryList();
  }

  function saveSharedToLibrary() {
    isSharedPreview = false;
    savedLocalSnapshot = null;
    activeDocId = `draft_${Date.now()}`;
    saveToLibrary(false);
    try { history.replaceState(null, '', window.location.pathname + window.location.search); } catch (_) {}
    syncAllUI();
    toast('공유 문서를 내 문서함에 저장했습니다.');
  }

  function renderLibraryList() {
    const host = document.getElementById('draftLibraryListContainer');
    if (!host) return;
    const list = readLibrary();
    if (!list.length) {
      host.innerHTML = `<div class="draft-lib-empty">아직 저장된 문서가 없습니다.<br/>상단의 <strong>현재 문서 저장</strong> 버튼으로 보관해 보세요.</div>`;
      return;
    }
    host.innerHTML = `<div class="draft-lib-list">` + list.map((it) => {
      const dt = it.updatedAt ? new Date(it.updatedAt).toLocaleString('ko-KR') : '';
      const sub = `${it.plan?.dateTime || '-'} · 담당: ${it.plan?.manager || '-'} · ${dt}`;
      return (
        `<div class="draft-lib-item">` +
        `<div class="draft-lib-item-info">` +
        `<div class="draft-lib-item-title">${esc(it.name || '제목 없음')}</div>` +
        `<div class="draft-lib-item-meta">${esc(sub)}</div>` +
        `</div>` +
        `<div class="draft-lib-item-actions">` +
        `<button type="button" class="draft-btn primary sm" onclick="NewtDraftPlanner.loadFromLibrary('${esc(it.id)}')">열기</button>` +
        `<button type="button" class="draft-btn sm" onclick="NewtDraftPlanner.duplicateFromLibrary('${esc(it.id)}')">복제</button>` +
        `<button type="button" class="draft-btn danger sm" onclick="NewtDraftPlanner.deleteFromLibrary('${esc(it.id)}')">삭제</button>` +
        `</div></div>`
      );
    }).join('') + `</div>`;
  }

  function openLibraryModal() {
    closeModals();
    renderLibraryList();
    document.getElementById('draftLibraryModal')?.classList.remove('hidden');
  }

  function loadFromLibrary(id) {
    const item = readLibrary().find((it) => it.id === id);
    if (!item) return;
    isSharedPreview = false;
    savedLocalSnapshot = null;
    planState = Object.assign({}, SAMPLE_CHRISTMAS_DRAFT, item.plan || {});
    options = Object.assign({}, DEFAULT_OPTIONS, item.options || {});
    manualOverrides = Object.assign({ title: null, bodyHtml: null }, item.manualOverrides || {});
    activeDocId = item.id;
    closeModals();
    syncAllUI();
    persistCurrentState();
    toast(`'${item.name}' 문서를 열었습니다.`);
  }

  function duplicateFromLibrary(id) {
    const list = readLibrary();
    const item = list.find((it) => it.id === id);
    if (!item) return;
    list.unshift({
      id: `draft_${Date.now()}`,
      name: `${item.name} (사본)`,
      plan: Object.assign({}, item.plan),
      options: Object.assign({}, item.options),
      manualOverrides: Object.assign({}, item.manualOverrides),
      updatedAt: new Date().toISOString(),
    });
    writeLibrary(list);
    renderLibraryList();
    toast('문서가 복제되었습니다.');
  }

  function deleteFromLibrary(id) {
    if (!confirm('이 문서를 문서함에서 삭제할까요?')) return;
    const list = readLibrary().filter((it) => it.id !== id);
    writeLibrary(list);
    if (activeDocId === id) activeDocId = null;
    renderLibraryList();
    toast('삭제되었습니다.');
  }

  function exportJsonBackup() {
    const payload = {
      app: 'NewtOffice-DraftPlanner',
      version: 1,
      exportedAt: new Date().toISOString(),
      orgSettings,
      current: { plan: planState, options, manualOverrides },
      library: readLibrary(),
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
    const name = `보물섬_기안문서_백업_${getTodayISO()}.json`;
    if (typeof window.triggerBlobDownload === 'function') {
      window.triggerBlobDownload(blob, name);
    }
    toast(`'${name}' 백업 완료!`);
  }

  function triggerJsonImport() {
    document.getElementById('draftJsonImportInput')?.click();
  }

  async function handleJsonFileSelect(e) {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    e.target.value = '';
    const text = await file.text();
    importJsonText(text);
  }

  function importJsonText(raw) {
    const parsed = safeJsonParse(raw, null);
    if (!parsed || parsed.app !== 'NewtOffice-DraftPlanner') {
      toast('올바른 기안 문서 백업 JSON 파일이 아닙니다.');
      return false;
    }
    if (parsed.orgSettings) {
      orgSettings = Object.assign({}, DEFAULT_ORG_SETTINGS, parsed.orgSettings);
      try { localStorage.setItem(STORAGE_KEYS.ORG, JSON.stringify(orgSettings)); } catch (_) {}
    }
    if (Array.isArray(parsed.library)) {
      writeLibrary(parsed.library);
    }
    if (parsed.current && parsed.current.plan) {
      planState = Object.assign({}, SAMPLE_CHRISTMAS_DRAFT, parsed.current.plan);
      options = Object.assign({}, DEFAULT_OPTIONS, parsed.current.options || {});
      manualOverrides = Object.assign({ title: null, bodyHtml: null }, parsed.current.manualOverrides || {});
    }
    if (typeof window.switchOfficeMode === 'function') window.switchOfficeMode('draft');
    syncAllUI();
    persistCurrentState();
    renderLibraryList();
    toast('기안 문서 백업을 불러왔습니다.');
    return true;
  }

  /* ==================== SETTINGS / SHARE / EXPORT MODALS ==================== */
  function openSettingsModal() {
    closeModals();
    const map = {
      orgNameInput: orgSettings.orgName,
      orgPrefixInput: orgSettings.docPrefix,
      orgRecipientInput: orgSettings.recipient,
      orgDocSeqInput: options.docSeq || '01',
      orgManagerInput: orgSettings.defaultManager,
      orgViaInput: orgSettings.via,
      orgDirLabelInput: orgSettings.directorLabel,
      orgDirNameInput: orgSettings.directorName,
      orgCeoLabelInput: orgSettings.ceoLabel,
      orgCeoNameInput: orgSettings.ceoName,
      orgAddressInput: orgSettings.address,
      orgPhoneInput: orgSettings.phone,
      orgEmailInput: orgSettings.email,
    };
    Object.entries(map).forEach(([id, val]) => {
      const el = document.getElementById(id);
      if (el) el.value = val ?? '';
    });
    document.getElementById('draftSettingsModal')?.classList.remove('hidden');
  }

  function saveSettingsFromModal() {
    const val = (id) => (document.getElementById(id)?.value || '').trim();
    const nextSeq = val('orgDocSeqInput') || '01';
    if (nextSeq !== options.docSeq) {
      options.docSeq = nextSeq;
      docSeqManuallySet = true;
    }
    saveOrgSettings({
      orgName: val('orgNameInput') || DEFAULT_ORG_SETTINGS.orgName,
      docPrefix: val('orgPrefixInput') || DEFAULT_ORG_SETTINGS.docPrefix,
      regulation: orgSettings.regulation || DEFAULT_ORG_SETTINGS.regulation,
      recipient: val('orgRecipientInput') || DEFAULT_ORG_SETTINGS.recipient,
      defaultManager: val('orgManagerInput') || DEFAULT_ORG_SETTINGS.defaultManager,
      via: val('orgViaInput'),
      directorLabel: val('orgDirLabelInput') || DEFAULT_ORG_SETTINGS.directorLabel,
      directorName: val('orgDirNameInput'),
      ceoLabel: val('orgCeoLabelInput') || DEFAULT_ORG_SETTINGS.ceoLabel,
      ceoName: val('orgCeoNameInput'),
      address: val('orgAddressInput'),
      phone: val('orgPhoneInput'),
      email: val('orgEmailInput'),
    });
    syncPlanFormFields();
    closeModals();
    toast('기관·결재선 설정이 적용되었습니다.');
  }

  function resetOrgDefaults() {
    if (!confirm('보물섬 그룹홈 기본 기관·결재선 정보로 복원할까요?')) return;
    options.docSeq = '01';
    saveOrgSettings(Object.assign({}, DEFAULT_ORG_SETTINGS));
    closeModals();
    toast('보물섬 그룹홈 기본 설정으로 복원되었습니다.');
  }

  async function openShareModal() {
    closeModals();
    const box = document.getElementById('draftShareUrlBox');
    document.getElementById('draftShareModal')?.classList.remove('hidden');
    if (box) box.value = '링크 생성 중...';
    const url = await generateShareUrl();
    if (box) box.value = url;
    try {
      await navigator.clipboard.writeText(url);
      toast('모바일 공유 링크가 클립보드에 복사되었습니다.');
    } catch (_) {}
  }

  async function copyShareUrlFromModal() {
    const box = document.getElementById('draftShareUrlBox');
    if (!box) return;
    box.select();
    try {
      await navigator.clipboard.writeText(box.value);
      toast('공유 링크를 복사했습니다.');
    } catch (_) {
      try {
        document.execCommand('copy');
        toast('공유 링크를 복사했습니다.');
      } catch (_) {
        toast('링크를 길게 눌러 복사해주세요.');
      }
    }
  }

  function openExportModal() {
    closeModals();
    document.getElementById('draftExportModal')?.classList.remove('hidden');
  }

  function closeModals() {
    document.querySelectorAll('.draft-modal').forEach((m) => m.classList.add('hidden'));
  }

  /* ==================== EXPOSED API ==================== */
  window.NewtDraftPlanner = {
    init,
    onEnterMode,
    switchMobilePane,
    adjustZoom,
    resetZoom,
    setExternalZoom,
    loadSample,
    createBlankDraft,
    restoreAutoDraft,
    toggleContentMode,
    toggleAttachment,
    openDatePicker,
    applyPickedDate,
    insertSymbolAtCursor,
    print,
    exportDoc,
    buildExportDocumentBody,
    copyRichHtml,
    openInNewtWord,
    saveToLibrary,
    saveSharedToLibrary,
    exitSharedPreview,
    openLibraryModal,
    loadFromLibrary,
    duplicateFromLibrary,
    deleteFromLibrary,
    exportJsonBackup,
    triggerJsonImport,
    handleJsonFileSelect,
    importJsonText,
    openSettingsModal,
    saveSettingsFromModal,
    resetOrgDefaults,
    openShareModal,
    copyShareUrlFromModal,
    openExportModal,
    closeModals,
    generateShareUrl,
    stepDocSeq,
    computeNextDocSeqForDate,
    buildInternalDraftModel: () => buildInternalDraftModel(planState, orgSettings, options),
    getState: () => ({ planState: Object.assign({}, planState), orgSettings: Object.assign({}, orgSettings), options: Object.assign({}, options), manualOverrides: Object.assign({}, manualOverrides), isSharedPreview }),
    setField: (field, value) => {
      planState[field] = value;
      if (field === 'planDate' && !activeDocId && !docSeqManuallySet) {
        options.docSeq = computeNextDocSeqForDate(planState.planDate, null);
      }
      syncPlanFormFields();
      renderDraftDocument(false);
      persistCurrentState();
    },
  };
})();
