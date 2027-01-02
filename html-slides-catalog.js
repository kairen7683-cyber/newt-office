/* NewtOffice Modular HTML Presentation Studio — Catalog, Themes, 16 Archetypes, Templates & SVG Charts (v26)
 * Self-contained module (window.NewtHtmlSlidesCatalog) designed for zero-friction future extraction.
 */
(function (root) {
  'use strict';

  const THEMES = {
    navy: {
      id: 'navy',
      name: '컨설팅 네이비',
      isDark: false,
      bg: '#f8fafc',
      surface: '#ffffff',
      primary: '#1e3a5f',
      accent: '#2563eb',
      accentSoft: '#eff6ff',
      text: '#0f172a',
      muted: '#475569',
      border: '#cbd5e1',
      invBg: '#0f2342',
      invSurface: 'rgba(255,255,255,0.08)',
      invText: '#f8fafc',
      invMuted: '#cbd5e1',
      chartPalette: ['#1e3a5f', '#2563eb', '#0ea5e9', '#64748b', '#10b981', '#f59e0b'],
    },
    clean: {
      id: 'clean',
      name: '클린 화이트',
      isDark: false,
      bg: '#ffffff',
      surface: '#f8fafc',
      primary: '#0f172a',
      accent: '#0284c7',
      accentSoft: '#e0f2fe',
      text: '#0f172a',
      muted: '#64748b',
      border: '#e2e8f0',
      invBg: '#0f172a',
      invSurface: 'rgba(255,255,255,0.08)',
      invText: '#f8fafc',
      invMuted: '#cbd5e1',
      chartPalette: ['#0f172a', '#0284c7', '#38bdf8', '#64748b', '#14b8a6', '#f97316'],
    },
    dark: {
      id: 'dark',
      name: '다크 테크',
      isDark: true,
      bg: '#0b1120',
      surface: '#131d33',
      primary: '#38bdf8',
      accent: '#818cf8',
      accentSoft: 'rgba(56,189,248,0.14)',
      text: '#f1f5f9',
      muted: '#94a3b8',
      border: '#1e2d4a',
      invBg: '#111827',
      invSurface: 'rgba(56,189,248,0.09)',
      invText: '#f8fafc',
      invMuted: '#cbd5e1',
      chartPalette: ['#38bdf8', '#818cf8', '#34d399', '#fbbf24', '#f472b6', '#60a5fa'],
    },
    emerald: {
      id: 'emerald',
      name: '에메랄드',
      isDark: false,
      bg: '#f4f9f6',
      surface: '#ffffff',
      primary: '#065f46',
      accent: '#10b981',
      accentSoft: '#ecfdf5',
      text: '#0f241c',
      muted: '#4b6358',
      border: '#c7ddd2',
      invBg: '#064e3b',
      invSurface: 'rgba(255,255,255,0.09)',
      invText: '#ecfdf5',
      invMuted: '#a7f3d0',
      chartPalette: ['#065f46', '#10b981', '#0d9488', '#3b82f6', '#f59e0b', '#64748b'],
    },
    coral: {
      id: 'coral',
      name: '선셋 코랄',
      isDark: false,
      bg: '#fff9f7',
      surface: '#ffffff',
      primary: '#9a3412',
      accent: '#ea580c',
      accentSoft: '#fff1eb',
      text: '#1f1612',
      muted: '#6b574e',
      border: '#f1d4c6',
      invBg: '#431407',
      invSurface: 'rgba(255,255,255,0.09)',
      invText: '#fff7ed',
      invMuted: '#fed7aa',
      chartPalette: ['#9a3412', '#ea580c', '#f59e0b', '#0f766e', '#2563eb', '#64748b'],
    },
    sand: {
      id: 'sand',
      name: '웜 샌드',
      isDark: false,
      bg: '#faf8f4',
      surface: '#ffffff',
      primary: '#292524',
      accent: '#b45309',
      accentSoft: '#fef3c7',
      text: '#1c1917',
      muted: '#57534e',
      border: '#e5dfd5',
      invBg: '#292524',
      invSurface: 'rgba(255,255,255,0.08)',
      invText: '#fafaf9',
      invMuted: '#d6d3d1',
      chartPalette: ['#292524', '#b45309', '#d97706', '#0f766e', '#475569', '#a8a29e'],
    },
    mckinsey: {
      id: 'mckinsey',
      name: '맥킨지 블루',
      isDark: false,
      bg: '#f5f7fb',
      surface: '#ffffff',
      primary: '#051c2c',
      accent: '#2251ff',
      accentSoft: '#eaf0ff',
      text: '#0a1628',
      muted: '#4b5563',
      border: '#d6dde8',
      invBg: '#051c2c',
      invSurface: 'rgba(255,255,255,0.09)',
      invText: '#f8fafc',
      invMuted: '#c7d2e5',
      chartPalette: ['#051c2c', '#2251ff', '#00a9f4', '#6b7280', '#10b981', '#94a3b8'],
    },
    apple: {
      id: 'apple',
      name: '키노트 다크',
      isDark: true,
      bg: '#09090b',
      surface: '#141417',
      primary: '#f4f4f5',
      accent: '#3b82f6',
      accentSoft: 'rgba(59,130,246,0.16)',
      text: '#fafafa',
      muted: '#a1a1aa',
      border: '#27272a',
      invBg: '#000000',
      invSurface: 'rgba(255,255,255,0.07)',
      invText: '#ffffff',
      invMuted: '#a1a1aa',
      chartPalette: ['#3b82f6', '#60a5fa', '#22d3ee', '#a78bfa', '#34d399', '#71717a'],
    },
    editorial: {
      id: 'editorial',
      name: '에디토리얼 버건디',
      isDark: false,
      bg: '#fbf8f6',
      surface: '#ffffff',
      primary: '#581c2b',
      accent: '#b45309',
      accentSoft: '#f9ecef',
      text: '#1f1518',
      muted: '#66555a',
      border: '#e5d8dc',
      invBg: '#3b0f1b',
      invSurface: 'rgba(255,255,255,0.09)',
      invText: '#fdf4f6',
      invMuted: '#e4c7cf',
      chartPalette: ['#581c2b', '#b45309', '#9f1239', '#64748b', '#0f766e', '#d6b4bc'],
    },
    slate: {
      id: 'slate',
      name: '모던 슬레이트',
      isDark: false,
      bg: '#f8fafc',
      surface: '#ffffff',
      primary: '#1e293b',
      accent: '#475569',
      accentSoft: '#eef2f6',
      text: '#0f172a',
      muted: '#64748b',
      border: '#dce3ec',
      invBg: '#0f172a',
      invSurface: 'rgba(255,255,255,0.08)',
      invText: '#f8fafc',
      invMuted: '#cbd5e1',
      chartPalette: ['#1e293b', '#3b82f6', '#64748b', '#94a3b8', '#0ea5e9', '#cbd5e1'],
    },
    forest: {
      id: 'forest',
      name: 'ESG 포레스트',
      isDark: false,
      bg: '#f3f7f4',
      surface: '#ffffff',
      primary: '#14532d',
      accent: '#16a34a',
      accentSoft: '#e7f5ec',
      text: '#102418',
      muted: '#4d6356',
      border: '#cde0d4',
      invBg: '#0f3d21',
      invSurface: 'rgba(255,255,255,0.09)',
      invText: '#f0fdf4',
      invMuted: '#bbf7d0',
      chartPalette: ['#14532d', '#16a34a', '#0d9488', '#ca8a04', '#475569', '#86efac'],
    },
    violet: {
      id: 'violet',
      name: '테크 바이올렛',
      isDark: false,
      bg: '#f7f6fc',
      surface: '#ffffff',
      primary: '#312e81',
      accent: '#7c3aed',
      accentSoft: '#efeafe',
      text: '#17132e',
      muted: '#5d5875',
      border: '#ddd8f0',
      invBg: '#1e1b4b',
      invSurface: 'rgba(255,255,255,0.09)',
      invText: '#f5f3ff',
      invMuted: '#c4b5fd',
      chartPalette: ['#312e81', '#7c3aed', '#2563eb', '#ec4899', '#06b6d4', '#94a3b8'],
    },
  };

  /* ==================== HARMONIC PALETTE GENERATOR (v30) ==================== */
  function normalizeHex(hex) {
    let h = String(hex || '').trim().replace(/^#/, '');
    if (h.length === 3) h = h.split('').map((c) => c + c).join('');
    if (!/^[0-9a-fA-F]{6}$/.test(h)) return '#1e3a5f';
    return `#${h.toLowerCase()}`;
  }

  function hexToHsl(hex) {
    const clean = normalizeHex(hex).slice(1);
    const r = parseInt(clean.slice(0, 2), 16) / 255;
    const g = parseInt(clean.slice(2, 4), 16) / 255;
    const b = parseInt(clean.slice(4, 6), 16) / 255;
    const max = Math.max(r, g, b), min = Math.min(r, g, b);
    let h = 0, s = 0;
    const l = (max + min) / 2;
    if (max !== min) {
      const d = max - min;
      s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
      if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
      else if (max === g) h = (b - r) / d + 2;
      else h = (r - g) / d + 4;
      h /= 6;
    }
    return { h: Math.round(h * 360), s: Math.round(s * 100), l: Math.round(l * 100) };
  }

  function hslToHex(h, s, l) {
    const hh = (((Number(h) || 0) % 360) + 360) % 360;
    const ss = Math.max(0, Math.min(100, Number(s) || 0)) / 100;
    const ll = Math.max(0, Math.min(100, Number(l) || 0)) / 100;
    const c = (1 - Math.abs(2 * ll - 1)) * ss;
    const x = c * (1 - Math.abs(((hh / 60) % 2) - 1));
    const m = ll - c / 2;
    let r = 0, g = 0, b = 0;
    if (hh < 60) [r, g, b] = [c, x, 0];
    else if (hh < 120) [r, g, b] = [x, c, 0];
    else if (hh < 180) [r, g, b] = [0, c, x];
    else if (hh < 240) [r, g, b] = [0, x, c];
    else if (hh < 300) [r, g, b] = [x, 0, c];
    else [r, g, b] = [c, 0, x];
    const toHex = (v) => Math.round((v + m) * 255).toString(16).padStart(2, '0');
    return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
  }

  function contrastTextForBg(hex) {
    const clean = normalizeHex(hex).slice(1);
    const r = parseInt(clean.slice(0, 2), 16) / 255;
    const g = parseInt(clean.slice(2, 4), 16) / 255;
    const b = parseInt(clean.slice(4, 6), 16) / 255;
    const lin = (c) => (c <= 0.03928 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4));
    const lum = 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b);
    return lum > 0.48 ? '#0f172a' : '#ffffff';
  }

  function generateHarmonicTheme(baseHex = '#1e3a5f', mode = 'light', harmony = 'analogous') {
    const norm = normalizeHex(baseHex);
    const { h, s, l } = hexToHsl(norm);
    const isDark = mode === 'dark';
    const baseS = Math.max(22, Math.min(82, s));
    const accentH = harmony === 'complement' ? (h + 180) % 360
      : (harmony === 'triadic' ? (h + 135) % 360
        : (harmony === 'mono' ? h : (h + 28) % 360));
    const auxH = harmony === 'complement' ? (h + 32) % 360 : (h + 200) % 360;

    if (isDark) {
      const primary = hslToHex(h, Math.min(72, baseS + 10), 68);
      const accent = hslToHex(accentH, Math.min(85, baseS + 18), 64);
      const bg = hslToHex(h, Math.min(28, Math.round(baseS * 0.4)), 8);
      const surface = hslToHex(h, Math.min(24, Math.round(baseS * 0.35)), 14);
      const border = hslToHex(h, Math.min(20, Math.round(baseS * 0.3)), 23);
      return {
        id: 'custom',
        name: `커스텀 다크 (${norm.toUpperCase()})`,
        baseHex: norm,
        mode: 'dark',
        harmony,
        isDark: true,
        bg,
        surface,
        primary,
        accent,
        accentSoft: hslToHex(accentH, Math.min(50, baseS), 20),
        text: '#f4f6fb',
        muted: hslToHex(h, 14, 68),
        border,
        invBg: hslToHex(h, Math.min(30, Math.round(baseS * 0.45)), 6),
        invSurface: 'rgba(255,255,255,0.08)',
        invText: '#f8fafc',
        invMuted: hslToHex(h, 14, 72),
        chartPalette: [
          accent,
          primary,
          hslToHex(auxH, 68, 60),
          hslToHex((h + 60) % 360, 56, 62),
          hslToHex(h, 24, 58),
          '#94a3b8',
        ],
      };
    }

    const primary = hslToHex(h, Math.min(68, baseS), Math.max(18, Math.min(34, l > 45 ? 26 : l)));
    const accent = hslToHex(accentH, Math.min(84, Math.max(48, baseS + 12)), 47);
    const bg = hslToHex(h, Math.min(22, Math.round(baseS * 0.25)), 97);
    const border = hslToHex(h, Math.min(18, Math.round(baseS * 0.22)), 86);
    const invBg = hslToHex(h, Math.min(52, Math.round(baseS * 0.75)), 13);
    return {
      id: 'custom',
      name: `커스텀 (${norm.toUpperCase()})`,
      baseHex: norm,
      mode: 'light',
      harmony,
      isDark: false,
      bg,
      surface: '#ffffff',
      primary,
      accent,
      accentSoft: hslToHex(accentH, Math.min(72, Math.max(38, baseS)), 94),
      text: hslToHex(h, 22, 12),
      muted: hslToHex(h, 14, 39),
      border,
      invBg,
      invSurface: 'rgba(255,255,255,0.09)',
      invText: '#f8fafc',
      invMuted: hslToHex(h, 16, 78),
      chartPalette: [
        primary,
        accent,
        hslToHex(accentH, 66, 62),
        hslToHex(auxH, 58, 46),
        hslToHex(h, 16, 48),
        hslToHex(h, 12, 66),
      ],
    };
  }

  function resolveDeckTheme(deck) {
    if (deck && deck.theme === 'custom' && deck.customTheme && deck.customTheme.primary) {
      return deck.customTheme;
    }
    return THEMES[deck?.theme] || THEMES.navy;
  }

  function uid(prefix = 'sl') {
    return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
  }

  function wf(inner) {
    return `<svg viewBox="0 0 120 68" class="ns-wf-svg" aria-hidden="true">${inner}</svg>`;
  }

  const CATEGORIES = ['전체', '기본 · 자유', '도입 · 구조', '데이터 · 차트', '비교 · 카드 · 전략', '시각 · 프로세스 · 소개'];

  const SLIDE_TYPES = [
    {
      id: 'cover',
      name: '표지 (Hero)',
      category: '도입 · 구조',
      desc: '강렬한 배지·제목·부제·발표 정보',
      wireframeSvg: wf('<rect x="0" y="0" width="120" height="68" rx="4" fill="currentColor" opacity="0.14"/><rect x="12" y="18" width="24" height="5" rx="2.5" fill="currentColor" opacity="0.65"/><rect x="12" y="28" width="76" height="9" rx="2" fill="currentColor" opacity="0.9"/><rect x="12" y="42" width="54" height="5" rx="2" fill="currentColor" opacity="0.45"/><rect x="12" y="53" width="38" height="3" rx="1.5" fill="currentColor" opacity="0.35"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'cover',
        variant: 'inverted',
        transition: 'fade',
        badge: 'EXECUTIVE PRESENTATION',
        title: '2027 전략 추진 및 핵심 실행 계획',
        subtitle: '데이터 기반 의사결정과 단계별 실행 로드맵을 한눈에 공유하는 HTML 보고서',
        meta: '발표자: 전략기획팀 · 2027년 1월',
        notes: '표지 슬라이드: 발표 목적과 핵심 기대효과를 한 문장으로 소개합니다.',
      }),
    },
    {
      id: 'agenda',
      name: '목차 / 아젠다',
      category: '도입 · 구조',
      desc: '2열 번호 카드로 발표 흐름 안내',
      wireframeSvg: wf('<rect x="10" y="8" width="34" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="46" height="16" rx="3" fill="currentColor" opacity="0.15"/><rect x="64" y="20" width="46" height="16" rx="3" fill="currentColor" opacity="0.15"/><rect x="10" y="42" width="46" height="16" rx="3" fill="currentColor" opacity="0.15"/><rect x="64" y="42" width="46" height="16" rx="3" fill="currentColor" opacity="0.15"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'agenda',
        variant: 'default',
        transition: 'fade',
        kicker: 'AGENDA',
        title: '오늘의 발표 목차',
        subtitle: '핵심 결론부터 세부 실행 계획까지 4단계로 구성했습니다.',
        items: [
          { num: '01', title: '현황 진단 및 핵심 과제', desc: '주요 성과 지표 및 병목 요인 점검' },
          { num: '02', title: '데이터 기반 대안 비교', desc: '시나리오별 비용·효과 정량 평가' },
          { num: '03', title: '핵심 전략 및 프로세스', desc: '우선순위 과제와 추진 체계 설계' },
          { num: '04', title: '로드맵 및 실행 체크리스트', desc: '분기별 마일스톤과 담당 조직 확정' },
        ],
        notes: '각 섹션별 핵심 질문과 예상 소요 시간을 안내합니다.',
      }),
    },
    {
      id: 'section',
      name: '섹션 구분',
      category: '도입 · 구조',
      desc: '큰 챕터 번호와 주제 전환 슬라이드',
      wireframeSvg: wf('<rect x="0" y="0" width="120" height="68" rx="4" fill="currentColor" opacity="0.14"/><text x="12" y="34" font-size="22" font-weight="800" fill="currentColor" opacity="0.45">02</text><rect x="12" y="40" width="68" height="8" rx="2" fill="currentColor" opacity="0.9"/><rect x="12" y="52" width="48" height="4" rx="2" fill="currentColor" opacity="0.45"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'section',
        variant: 'inverted',
        transition: 'slide',
        num: '02',
        title: '데이터 기반 대안 분석',
        subtitle: '정량적 지표와 실측 비용을 바탕으로 최적의 의사결정을 도출합니다.',
        notes: '청중의 시선을 환기하며 다음 섹션으로 자연스럽게 넘어갑니다.',
      }),
    },
    {
      id: 'exec_summary',
      name: '임원 요약',
      category: '데이터 · 차트',
      desc: '상단 핵심 결론 + 3개 근거 카드',
      wireframeSvg: wf('<rect x="10" y="8" width="42" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="19" width="100" height="14" rx="3" fill="currentColor" opacity="0.28"/><rect x="10" y="38" width="30" height="22" rx="3" fill="currentColor" opacity="0.14"/><rect x="45" y="38" width="30" height="22" rx="3" fill="currentColor" opacity="0.14"/><rect x="80" y="38" width="30" height="22" rx="3" fill="currentColor" opacity="0.14"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'exec_summary',
        variant: 'default',
        transition: 'fade',
        kicker: 'EXECUTIVE SUMMARY',
        title: '핵심 결론 요약',
        subtitle: '결론 우선(Bottom-Line Up Front) 관점의 의사결정 요약',
        headline: '자동화·표준화 투자를 통해 연간 운영 비용 28% 절감과 납기 준수율 98% 달성이 가능합니다.',
        points: [
          { label: '근거 01', title: '비용 구조 개선', body: '반복 수작업 공정의 65%를 디지털 워크플로로 전환해 고정비 부담을 축소합니다.' },
          { label: '근거 02', title: '리드타임 단축', body: '승인·검토 병목을 제거하여 평균 처리 기간을 14일에서 5일로 단축합니다.' },
          { label: '근거 03', title: '리스크 통제', body: '단계별 파일럿 검증으로 전환 리스크를 최소화하며 2분기 내 BEP에 도달합니다.' },
        ],
        notes: '경영진 보고 시 이 장표 하나만으로도 전체 결론이 전달되도록 강조합니다.',
      }),
    },
    {
      id: 'kpi',
      name: 'KPI 핵심 지표',
      category: '데이터 · 차트',
      desc: '4열 대형 숫자 카드 + 증감 배지',
      wireframeSvg: wf('<rect x="10" y="8" width="40" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="22" height="26" rx="3" fill="currentColor" opacity="0.16"/><rect x="36" y="20" width="22" height="26" rx="3" fill="currentColor" opacity="0.16"/><rect x="62" y="20" width="22" height="26" rx="3" fill="currentColor" opacity="0.16"/><rect x="88" y="20" width="22" height="26" rx="3" fill="currentColor" opacity="0.16"/><rect x="10" y="52" width="100" height="9" rx="3" fill="currentColor" opacity="0.22"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'kpi',
        variant: 'default',
        transition: 'fade',
        kicker: 'KEY METRICS',
        title: '핵심 성과 지표 (KPI)',
        subtitle: '전년 동기 대비 주요 목표 달성 현황',
        metrics: [
          { label: '연간 절감 효과', value: '₩4.2억', delta: '+28%', trend: 'up', note: '고정비·구독료 절감 합산' },
          { label: '처리 속도 개선', value: '2.8×', delta: '-64%', trend: 'up', note: '평균 리드타임 14일 → 5일' },
          { label: '품질 적합률', value: '99.2%', delta: '+1.8%p', trend: 'up', note: '재작업 비율 역대 최저' },
          { label: '예산 집행률', value: '82%', delta: '정상', trend: 'flat', note: '잔여 예산 ₩7,800만' },
        ],
        insight: '핵심 인사이트: 4개 주요 KPI 모두 목표치를 상회하고 있으며, 3분기부터 절감 효과가 본격 확대됩니다.',
        notes: '각 지표의 측정 기준 시점과 산출 근거를 간략히 설명합니다.',
      }),
    },
    {
      id: 'chart',
      name: '차트 + 인사이트',
      category: '데이터 · 차트',
      desc: 'SVG 막대·가로막대·꺾은선·도넛 차트',
      wireframeSvg: wf('<rect x="10" y="8" width="44" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="60" height="40" rx="3" fill="currentColor" opacity="0.1"/><rect x="18" y="40" width="8" height="14" rx="1" fill="currentColor" opacity="0.65"/><rect x="30" y="30" width="8" height="24" rx="1" fill="currentColor" opacity="0.85"/><rect x="42" y="35" width="8" height="19" rx="1" fill="currentColor" opacity="0.65"/><rect x="54" y="26" width="8" height="28" rx="1" fill="currentColor" opacity="0.9"/><rect x="76" y="20" width="34" height="11" rx="2" fill="currentColor" opacity="0.16"/><rect x="76" y="34" width="34" height="11" rx="2" fill="currentColor" opacity="0.16"/><rect x="76" y="48" width="34" height="11" rx="2" fill="currentColor" opacity="0.16"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'chart',
        variant: 'default',
        transition: 'fade',
        kicker: 'DATA ANALYSIS',
        title: '분기별 성과 추이 및 시사점',
        subtitle: '실적 상승 요인과 하반기 집중 전략',
        chartType: 'bar',
        chartTitle: '분기별 매출/절감 추이 (단위: 백만원)',
        labels: ['1Q', '2Q', '3Q', '4Q(목표)'],
        values: [142, 188, 234, 290],
        unit: '',
        insights: [
          { title: '꾸준한 우상향 성장', body: '1분기 대비 4분기 목표치가 2배 이상(+104%) 확대되었습니다.' },
          { title: '2분기 변곡점 확보', body: '자동화 파이프라인 적용 직후 처리 효율이 32% 급증했습니다.' },
          { title: '4분기 목표 달성 조건', body: '핵심 고객 2곳 조기 전환 시 목표치를 초과 달성할 수 있습니다.' },
        ],
        notes: '우측 인사이트 카드의 수치는 우측 편집 패널에서 차트 데이터와 함께 수정 가능합니다.',
      }),
    },
    {
      id: 'table',
      name: '비교표 / 테이블',
      category: '데이터 · 차트',
      desc: '추천 열 강조가 가능한 인라인 편집 표',
      wireframeSvg: wf('<rect x="10" y="8" width="42" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="100" height="8" rx="2" fill="currentColor" opacity="0.6"/><rect x="10" y="31" width="100" height="8" rx="1" fill="currentColor" opacity="0.12"/><rect x="10" y="41" width="100" height="8" rx="1" fill="currentColor" opacity="0.18"/><rect x="10" y="51" width="100" height="8" rx="1" fill="currentColor" opacity="0.12"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'table',
        variant: 'default',
        transition: 'fade',
        kicker: 'COMPARISON MATRIX',
        title: '대안별 정량 비교 매트릭스',
        subtitle: '초기 투자비·유지비·전환 기간 기준 종합 평가',
        headers: ['평가 항목', '대안 A (기존 유지)', '대안 B (하이브리드)', '대안 C (추천안)'],
        rows: [
          ['초기 구축 비용', '₩0', '₩2,400만', '₩1,200만'],
          ['연간 운영 비용', '₩8,600만', '₩5,200만', '₩3,100만'],
          ['전환 소요 기간', '-', '16주', '6주'],
          ['확장성 · 호환성', '보통', '우수', '최우수'],
          ['3년 총소유비용(TCO)', '₩2.58억', '₩1.80억', '₩1.05억'],
        ],
        highlightCol: 3,
        footnote: '※ 단가 및 일정은 2027년 1월 내부 견적 기준이며 부가세 별도입니다.',
        notes: '추천안(C안)의 3년 TCO 절감 폭을 강조합니다.',
      }),
    },
    {
      id: 'two_col',
      name: '2단 비교 (As-Is / To-Be)',
      category: '비교 · 카드 · 전략',
      desc: '좌우 대비 카드 + 하단 핵심 결론',
      wireframeSvg: wf('<rect x="10" y="8" width="46" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="47" height="29" rx="3" fill="currentColor" opacity="0.14"/><rect x="63" y="20" width="47" height="29" rx="3" fill="currentColor" opacity="0.24"/><rect x="10" y="53" width="100" height="8" rx="3" fill="currentColor" opacity="0.18"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'two_col',
        variant: 'default',
        transition: 'fade',
        kicker: 'BEFORE & AFTER',
        title: '기존 방식 vs 신규 체계 비교',
        subtitle: '업무 생산성과 품질 통제 측면의 구조적 변화',
        leftTag: 'AS-IS · 기존',
        leftTitle: '분산된 수작업 기반 운영',
        leftItems: [
          '담당자별 문서 양식과 수식 기준이 상이',
          '보고서 취합 및 수정에 주당 6시간 이상 소요',
          '버전 충돌로 최신본 식별 및 이력 추적 어려움',
          '모바일·외부 환경에서 즉시 확인 및 편집 제한',
        ],
        rightTag: 'TO-BE · 신규',
        rightTitle: '표준화·자동화된 통합 플랫폼',
        rightItems: [
          '클릭 한 번으로 통일된 임원급 HTML 보고서 완성',
          'AI 초안 생성 및 표/차트 연동으로 작성 시간 70% 단축',
          '개인 클라우드 단일 저장소로 최신본 실시간 동기화',
          '브라우저만으로 PC·태블릿·모바일 완벽 발표 지원',
        ],
        takeaway: '결론: 문서 제작 시간을 줄이고, 실제 전략 검토와 의사결정에 집중하는 체계로 전환합니다.',
        notes: '변화의 핵심을 청중이 체감할 수 있는 전/후 대비 포인트로 설명합니다.',
      }),
    },
    {
      id: 'three_col',
      name: '3열 핵심 카드',
      category: '비교 · 카드 · 전략',
      desc: '번호 배지·설명·하이라이트 수치 3열',
      wireframeSvg: wf('<rect x="10" y="8" width="42" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="30" height="40" rx="3" fill="currentColor" opacity="0.16"/><rect x="45" y="20" width="30" height="40" rx="3" fill="currentColor" opacity="0.16"/><rect x="80" y="20" width="30" height="40" rx="3" fill="currentColor" opacity="0.16"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'three_col',
        variant: 'default',
        transition: 'fade',
        kicker: 'STRATEGIC PILLARS',
        title: '3대 핵심 추진 전략',
        subtitle: '목표 달성을 위해 집중할 우선순위 축',
        cards: [
          { badge: '01', title: '표준화 & 품질 고도화', body: '부서별 보고서·데이터 포맷을 단일 템플릿으로 통합해 일관된 품질을 확보합니다.', highlight: '재작업 -50%' },
          { badge: '02', title: 'AI 업무 자동화', body: '초안 작성, 요약, 수치 비교를 AI가 선행 처리해 검토 효율을 극대화합니다.', highlight: '작성시간 -70%' },
          { badge: '03', title: '투명한 지표 관리', body: '실시간 KPI 대시보드와 단일 클라우드로 조직 간 정보 격차를 해소합니다.', highlight: '가시성 100%' },
        ],
        notes: '3개 축이 상호 보완적으로 연결됨을 강조합니다.',
      }),
    },
    {
      id: 'swot',
      name: '2×2 매트릭스 (SWOT)',
      category: '비교 · 카드 · 전략',
      desc: 'SWOT 또는 중요/긴급 4분면 분석',
      wireframeSvg: wf('<rect x="10" y="8" width="42" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="48" height="19" rx="3" fill="currentColor" opacity="0.22"/><rect x="62" y="20" width="48" height="19" rx="3" fill="currentColor" opacity="0.14"/><rect x="10" y="42" width="48" height="19" rx="3" fill="currentColor" opacity="0.18"/><rect x="62" y="42" width="48" height="19" rx="3" fill="currentColor" opacity="0.12"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'swot',
        variant: 'default',
        transition: 'fade',
        kicker: 'STRATEGIC MATRIX',
        title: 'SWOT 전략 진단',
        subtitle: '내부 역량과 외부 환경 요인 종합 분석',
        quadrants: [
          { key: 'S', title: '강점 (Strengths)', color: '#1e3a5f', items: ['높은 도메인 전문성과 실측 데이터 축적', '빠른 내부 의사결정 및 실행 민첩성'] },
          { key: 'W', title: '약점 (Weaknesses)', color: '#b45309', items: ['수작업 리포팅 비중 및 담당자 의존도', '부서 간 데이터 표준화 미흡'] },
          { key: 'O', title: '기회 (Opportunities)', color: '#047857', items: ['생성형 AI 도입을 통한 생산성 도약 기회', '경량 웹 기반 협업 환경 수요 급증'] },
          { key: 'T', title: '위협 (Threats)', color: '#b91c1c', items: ['경쟁사의 빠른 디지털 전환 속도', '원자재·인건비 변동성 확대'] },
        ],
        notes: '강점으로 기회를 극대화(SO)하고 약점 보완 전략(WO)을 연계합니다.',
      }),
    },
    {
      id: 'quote',
      name: '핵심 메시지 / 인용구',
      category: '도입 · 구조',
      desc: '큰 임팩트 문구와 근거 지표 2개',
      wireframeSvg: wf('<rect x="14" y="16" width="12" height="10" rx="2" fill="currentColor" opacity="0.45"/><rect x="14" y="30" width="90" height="7" rx="2" fill="currentColor" opacity="0.85"/><rect x="14" y="40" width="66" height="6" rx="2" fill="currentColor" opacity="0.65"/><rect x="14" y="53" width="32" height="6" rx="2" fill="currentColor" opacity="0.25"/><rect x="54" y="53" width="32" height="6" rx="2" fill="currentColor" opacity="0.25"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'quote',
        variant: 'inverted',
        transition: 'zoom',
        kicker: 'KEY TAKEAWAY',
        quote: '“복잡한 도구를 배우는 데 시간을 쓰지 말고, 더 나은 결론과 설득력 있는 스토리에 집중하십시오.”',
        author: '전략기획실',
        role: '2027 업무 혁신 원칙',
        stats: [
          { label: '평균 보고 준비 시간', value: '3.5h → 45m' },
          { label: '의사결정 리드타임', value: '-55%' },
        ],
        notes: '발표 중 가장 기억에 남기고 싶은 단 한 문장을 전달하는 슬라이드입니다.',
      }),
    },
    {
      id: 'process',
      name: '프로세스 플로우',
      category: '시각 · 프로세스 · 소개',
      desc: '단계별 화살표 연결 (SmartArt 대체)',
      wireframeSvg: wf('<rect x="10" y="8" width="44" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="8" y="24" width="22" height="30" rx="3" fill="currentColor" opacity="0.2"/><path d="M32 39h3" stroke="currentColor" stroke-width="2"/><rect x="37" y="24" width="22" height="30" rx="3" fill="currentColor" opacity="0.2"/><path d="M61 39h3" stroke="currentColor" stroke-width="2"/><rect x="66" y="24" width="22" height="30" rx="3" fill="currentColor" opacity="0.2"/><path d="M90 39h3" stroke="currentColor" stroke-width="2"/><rect x="95" y="24" width="18" height="30" rx="3" fill="currentColor" opacity="0.2"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'process',
        variant: 'default',
        transition: 'slide',
        kicker: 'WORKFLOW / PROCESS',
        title: '핵심 추진 프로세스 (4단계)',
        subtitle: '요구사항 정의부터 성과 확산까지 표준 실행 흐름',
        steps: [
          { num: '01', title: '진단 및 목표 설정', desc: '현황 데이터 수집, 병목 구간 식별 및 KPI 기준선 수립' },
          { num: '02', title: '설계 및 프로토타입', desc: '핵심 시나리오 기반 템플릿·자동화 흐름 설계' },
          { num: '03', title: '파일럿 검증', desc: '소규모 실무 적용 후 정량 효과와 사용자 피드백 반영' },
          { num: '04', title: '전사 확산 · 정착', desc: '표준 매뉴얼 배포 및 월간 성과 리뷰 체계 운영' },
        ],
        notes: '각 단계의 게이트(완료 기준)와 소요 주기를 덧붙여 설명합니다.',
      }),
    },
    {
      id: 'timeline',
      name: '로드맵 / 타임라인',
      category: '시각 · 프로세스 · 소개',
      desc: '가로 마일스톤 트랙 (4~5분기)',
      wireframeSvg: wf('<rect x="10" y="8" width="44" height="6" rx="2" fill="currentColor" opacity="0.85"/><line x1="14" y1="31" x2="106" y2="31" stroke="currentColor" stroke-width="2.5" opacity="0.45"/><circle cx="22" cy="31" r="4" fill="currentColor"/><circle cx="48" cy="31" r="4" fill="currentColor"/><circle cx="74" cy="31" r="4" fill="currentColor"/><circle cx="100" cy="31" r="4" fill="currentColor"/><rect x="12" y="39" width="20" height="19" rx="2" fill="currentColor" opacity="0.14"/><rect x="38" y="39" width="20" height="19" rx="2" fill="currentColor" opacity="0.14"/><rect x="64" y="39" width="20" height="19" rx="2" fill="currentColor" opacity="0.14"/><rect x="90" y="39" width="20" height="19" rx="2" fill="currentColor" opacity="0.14"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'timeline',
        variant: 'default',
        transition: 'slide',
        kicker: 'ROADMAP 2027',
        title: '분기별 추진 로드맵',
        subtitle: '단계별 주요 마일스톤 및 산출물 계획',
        milestones: [
          { date: '1Q', title: '기반 구축', desc: '표준 템플릿 정의, 데이터 연동 및 파일럿 범위 확정' },
          { date: '2Q', title: '파일럿 운영', desc: '핵심 팀 실사용 검증, 피드백 반영 및 자동화 고도화' },
          { date: '3Q', title: '본격 확산', desc: '전 부서 배포, 교육 세션 진행 및 KPI 추적 시작' },
          { date: '4Q', title: '최적화 · 정착', desc: '성과 결산 보고, 연간 절감액 확정 및 차년도 계획' },
        ],
        notes: '중요 의사결정 시점(Go/No-Go)을 중심으로 설명합니다.',
      }),
    },
    {
      id: 'checklist',
      name: '실행 과제 / 체크리스트',
      category: '시각 · 프로세스 · 소개',
      desc: '담당자·기한·클릭 가능한 상태 배지',
      wireframeSvg: wf('<rect x="10" y="8" width="46" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="100" height="8" rx="2" fill="currentColor" opacity="0.16"/><rect x="10" y="31" width="100" height="8" rx="2" fill="currentColor" opacity="0.12"/><rect x="10" y="42" width="100" height="8" rx="2" fill="currentColor" opacity="0.16"/><rect x="10" y="53" width="100" height="8" rx="2" fill="currentColor" opacity="0.12"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'checklist',
        variant: 'default',
        transition: 'fade',
        kicker: 'ACTION PLAN',
        title: '핵심 실행 과제 및 일정',
        subtitle: '상태 배지를 클릭해 완료/진행중/예정을 즉시 전환할 수 있습니다.',
        tasks: [
          { task: '현행 보고서 유형 및 주요 KPI 목록 확정', owner: '전략기획팀', due: '01.15', status: '완료' },
          { task: '핵심 데이터 원천(Excel·DB) 정합성 검증', owner: '데이터팀', due: '01.29', status: '진행중' },
          { task: '파일럿 부서 대상 시연 및 피드백 수렴', owner: '사업운영팀', due: '02.12', status: '예정' },
          { task: '최종 실행 예산 및 승인 품의 상정', owner: '경영지원팀', due: '02.26', status: '예정' },
        ],
        notes: '회의 종료 전 담당자와 기한에 대한 최종 합의를 이끌어냅니다.',
      }),
    },
    {
      id: 'image_split',
      name: '이미지 + 설명 분할',
      category: '시각 · 프로세스 · 소개',
      desc: '좌/우 이미지 업로드 + 핵심 포인트',
      wireframeSvg: wf('<rect x="10" y="10" width="46" height="48" rx="3" fill="currentColor" opacity="0.18"/><circle cx="24" cy="24" r="4" fill="currentColor" opacity="0.5"/><path d="M14 50l14-14 10 9 8-7 6 12z" fill="currentColor" opacity="0.45"/><rect x="64" y="14" width="44" height="7" rx="2" fill="currentColor" opacity="0.85"/><rect x="64" y="27" width="40" height="4" rx="2" fill="currentColor" opacity="0.45"/><rect x="64" y="36" width="38" height="4" rx="2" fill="currentColor" opacity="0.45"/><rect x="64" y="45" width="34" height="4" rx="2" fill="currentColor" opacity="0.45"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'image_split',
        variant: 'default',
        transition: 'fade',
        kicker: 'VISUAL SPOTLIGHT',
        title: '핵심 현장 · 화면 스포트라이트',
        subtitle: '우측 편집 패널에서 이미지를 업로드하거나 좌/우 배치를 전환하세요.',
        side: 'right',
        imageUrl: '',
        caption: '이미지를 클릭하거나 우측 패널에서 파일/URL을 지정하세요.',
        bullets: [
          '직관적인 시각 자료로 복잡한 구조를 3초 안에 전달',
          '제품 사진, 공정 흐름도, 캡처 화면, 건축 조감도 활용',
          'HTML 단일 파일로 저장 시 업로드한 이미지도 내부에 안전하게 포함',
        ],
        notes: '시각 자료에서 청중이 주목해야 할 핵심 영역을 짚어줍니다.',
      }),
    },
    {
      id: 'closing',
      name: '마무리 / Q&A',
      category: '도입 · 구조',
      desc: '감사 인사·다음 단계·연락처 요약',
      wireframeSvg: wf('<rect x="0" y="0" width="120" height="68" rx="4" fill="currentColor" opacity="0.14"/><rect x="26" y="19" width="68" height="10" rx="2" fill="currentColor" opacity="0.9"/><rect x="36" y="34" width="48" height="4" rx="2" fill="currentColor" opacity="0.5"/><rect x="24" y="46" width="72" height="10" rx="3" fill="currentColor" opacity="0.24"/>'),
      createDefault: () => ({
        id: uid(),
        type: 'closing',
        variant: 'inverted',
        transition: 'fade',
        badge: 'THANK YOU · Q&A',
        title: '경청해 주셔서 감사합니다',
        subtitle: '질문 및 추가 의견이 있으시면 편하게 말씀해 주세요.',
        actions: ['승인 요청: 1분기 파일럿 예산 집행 확정', '다음 회의: 2주 후 중간 점검 리뷰'],
        contact: '문의: 전략기획팀 · NewtOffice HTML Slides',
        notes: '발표를 마무리하며 즉시 의사결정이 필요한 사항을 한 번 더 상기시킵니다.',
      }),
    },
    /* ==================== 14 NEW STYLE-AGNOSTIC LAYOUTS (TOTAL 30) ==================== */
    {
      id: 'blank',
      name: '빈 캔버스 (자유 배치)',
      category: '기본 · 자유',
      desc: '아무 제약 없이 텍스트·도형·그래프를 자유 배치',
      wireframeSvg: wf('<rect x="8" y="8" width="104" height="52" rx="4" fill="none" stroke="currentColor" stroke-width="1.8" stroke-dasharray="5 4" opacity="0.55"/><text x="60" y="38" font-size="11" text-anchor="middle" fill="currentColor" opacity="0.55">FREE CANVAS</text>'),
      createDefault: () => ({
        id: uid(), type: 'blank', variant: 'default', transition: 'fade',
        notes: '리본 메뉴에서 텍스트 상자, 도형, 그래프, 이미지를 자유롭게 올려 꾸미세요.',
      }),
    },
    {
      id: 'title_body',
      name: '제목 + 자유 본문',
      category: '기본 · 자유',
      desc: '강의·메모·보고서 어디에나 쓰는 범용 레이아웃',
      wireframeSvg: wf('<rect x="10" y="8" width="60" height="7" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="21" width="100" height="39" rx="3" fill="currentColor" opacity="0.12"/><rect x="16" y="28" width="84" height="4" rx="2" fill="currentColor" opacity="0.4"/><rect x="16" y="37" width="76" height="4" rx="2" fill="currentColor" opacity="0.35"/><rect x="16" y="46" width="64" height="4" rx="2" fill="currentColor" opacity="0.3"/>'),
      createDefault: () => ({
        id: uid(), type: 'title_body', variant: 'default', transition: 'fade',
        kicker: 'NOTE / CONTENT',
        title: '핵심 내용 정리',
        subtitle: '클릭해서 자유롭게 문장을 수정하거나 도형·그래프를 추가하세요.',
        body: '• 첫 번째 핵심 포인트를 간결하고 명확하게 작성하세요.\n\n• 배경 설명, 수치 근거, 또는 참고해야 할 제약 조건을 자유롭게 정리할 수 있습니다.\n\n• 상단 리본 메뉴에서 글자체·크기·색상 변경과 자유 개체 삽입이 모두 가능합니다.',
        notes: '범용 텍스트 슬라이드입니다.',
      }),
    },
    {
      id: 'two_col_text',
      name: '2단 자유 칼럼',
      category: '기본 · 자유',
      desc: '매거진·리포트 스타일 좌/우 2열 본문',
      wireframeSvg: wf('<rect x="10" y="8" width="52" height="7" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="22" width="46" height="38" rx="3" fill="currentColor" opacity="0.14"/><rect x="64" y="22" width="46" height="38" rx="3" fill="currentColor" opacity="0.14"/><rect x="16" y="28" width="28" height="4" rx="1.5" fill="currentColor" opacity="0.65"/><rect x="70" y="28" width="28" height="4" rx="1.5" fill="currentColor" opacity="0.65"/>'),
      createDefault: () => ({
        id: uid(), type: 'two_col_text', variant: 'default', transition: 'fade',
        kicker: 'EDITORIAL LAYOUT',
        title: '배경 및 주요 시사점',
        subtitle: '좌우 2개 칼럼으로 맥락과 결론을 분리해 가독성을 높입니다.',
        leftHeading: '현황 및 문제 정의',
        leftBody: '복잡한 데이터를 한 페이지에 나열하기보다 핵심 맥락과 원인을 먼저 정리해 청중의 이해를 돕습니다.\n\n주요 이해관계자 인터뷰와 실측 결과를 기반으로 핵심 이슈 3가지를 도출했습니다.',
        rightHeading: '해결 방향 및 제안',
        rightBody: '단기 실행 가능한 개선 과제부터 우선 착수하고, 중장기 구조 개편은 단계별 검증을 거쳐 확산합니다.\n\n실행 과정에서 예상되는 리스크는 월간 점검 회의를 통해 관리합니다.',
        notes: '좌우 두 영역의 균형을 맞추어 간결하게 작성합니다.',
      }),
    },
    {
      id: 'big_number',
      name: '초대형 숫자 히어로',
      category: '데이터 · 차트',
      desc: '단 하나의 압도적 핵심 수치 + 근거 2개',
      wireframeSvg: wf('<rect x="10" y="10" width="38" height="5" rx="2" fill="currentColor" opacity="0.5"/><text x="10" y="42" font-size="24" font-weight="900" fill="currentColor" opacity="0.85">98%</text><rect x="68" y="18" width="42" height="16" rx="3" fill="currentColor" opacity="0.16"/><rect x="68" y="38" width="42" height="16" rx="3" fill="currentColor" opacity="0.16"/>'),
      createDefault: () => ({
        id: uid(), type: 'big_number', variant: 'inverted', transition: 'zoom',
        kicker: 'HEADLINE STAT',
        bigValue: '98.4%',
        bigLabel: '고객 만족도 및 목표 달성률',
        headline: '신규 프로세스 도입 이후 재작업과 문의 건수가 절반 이하로 감소했습니다.',
        subStats: [
          { value: '4.2시간', label: '월평균 작업 시간 절감' },
          { value: '12개 부서', label: '표준화 적용 완료 조직' },
        ],
        notes: '가장 강조하고 싶은 단일 성과 지표를 각인시킵니다.',
      }),
    },
    {
      id: 'dual_chart',
      name: '2중 그래프 비교',
      category: '데이터 · 차트',
      desc: '좌/우 2개의 독립 SVG 차트 나란히 비교',
      wireframeSvg: wf('<rect x="10" y="8" width="46" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="47" height="40" rx="3" fill="currentColor" opacity="0.12"/><rect x="18" y="36" width="7" height="16" fill="currentColor" opacity="0.7"/><rect x="29" y="28" width="7" height="24" fill="currentColor" opacity="0.85"/><rect x="40" y="32" width="7" height="20" fill="currentColor" opacity="0.65"/><rect x="63" y="20" width="47" height="40" rx="3" fill="currentColor" opacity="0.12"/><circle cx="86.5" cy="40" r="12" fill="none" stroke="currentColor" stroke-width="5" opacity="0.75"/>'),
      createDefault: () => ({
        id: uid(), type: 'dual_chart', variant: 'default', transition: 'fade',
        kicker: 'DUAL ANALYTICS',
        title: '추세 및 비중 동시 비교',
        subtitle: '좌측·우측 그래프 유형과 데이터를 각각 따로 수정할 수 있습니다.',
        leftChart: { chartType: 'bar', chartTitle: '분기별 추이 (백만원)', labels: ['1Q', '2Q', '3Q', '4Q'], values: [120, 165, 210, 260], unit: '' },
        rightChart: { chartType: 'donut', chartTitle: '비용 구성 비중 (%)', labels: ['인건비', '인프라', '마케팅', '기타'], values: [42, 26, 20, 12], unit: '%' },
        notes: '규모 추이와 구성 비중을 한 화면에 비교해 설득력을 높입니다.',
      }),
    },
    {
      id: 'funnel',
      name: '퍼널 / 단계 전환율',
      category: '데이터 · 차트',
      desc: '4단계 유입·수율·전환 흐름 막대 시각화',
      wireframeSvg: wf('<rect x="10" y="8" width="44" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="14" y="20" width="92" height="8" rx="4" fill="currentColor" opacity="0.85"/><rect x="24" y="31" width="72" height="8" rx="4" fill="currentColor" opacity="0.65"/><rect x="34" y="42" width="52" height="8" rx="4" fill="currentColor" opacity="0.45"/><rect x="44" y="53" width="32" height="8" rx="4" fill="currentColor" opacity="0.32"/>'),
      createDefault: () => ({
        id: uid(), type: 'funnel', variant: 'default', transition: 'slide',
        kicker: 'CONVERSION FUNNEL',
        title: '단계별 전환 퍼널 분석',
        subtitle: '각 단계의 규모와 직전 단계 대비 유지율을 한눈에 점검합니다.',
        stages: [
          { label: '1단계 · 초기 리드 / 투입', value: '1,200건', pct: 100, note: '기준 모수' },
          { label: '2단계 · 1차 검토 통과', value: '780건', pct: 65, note: '전환율 65%' },
          { label: '3단계 · 실무 검증 / 견적', value: '390건', pct: 33, note: '전환율 50%' },
          { label: '4단계 · 최종 채택 / 수주', value: '185건', pct: 15, note: '최종 15.4%' },
        ],
        notes: '가장 큰 이탈이 발생하는 구간을 짚어 개선 아이디어를 연결하세요.',
      }),
    },
    {
      id: 'bento',
      name: '벤토 그리드 (Bento)',
      category: '비교 · 카드 · 전략',
      desc: 'Keynote 스타일 비대칭 모던 카드 조합',
      wireframeSvg: wf('<rect x="10" y="8" width="42" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="48" height="40" rx="4" fill="currentColor" opacity="0.28"/><rect x="62" y="20" width="22" height="18" rx="3" fill="currentColor" opacity="0.18"/><rect x="88" y="20" width="22" height="18" rx="3" fill="currentColor" opacity="0.18"/><rect x="62" y="42" width="48" height="18" rx="3" fill="currentColor" opacity="0.22"/>'),
      createDefault: () => ({
        id: uid(), type: 'bento', variant: 'default', transition: 'fade',
        kicker: 'HIGHLIGHTS',
        title: '핵심 하이라이트 한눈에 보기',
        subtitle: '주요 성과·지표·특장점을 감각적인 비대칭 카드로 구성했습니다.',
        heroCard: { badge: 'MAIN FOCUS', stat: '3.2×', title: '생산성 향상', body: '표준 템플릿과 AI 보조 결합으로 기획·작성·보고 전 과정의 속도를 끌어올렸습니다.' },
        smallLeft: { value: '30종', label: '즉시 선택 가능한 레이아웃' },
        smallRight: { value: '100%', label: '단일 HTML 오프라인 호환' },
        wideCard: { title: '원클릭 편집 자유도', body: '텍스트·도형·그래프·색상·글자체·크기·위치를 파워포인트처럼 자유롭게 조정하고 바로 발표할 수 있습니다.' },
        notes: '발표의 하이라이트나 제품 특징 요약에 매우 잘 어울리는 레이아웃입니다.',
      }),
    },
    {
      id: 'four_col',
      name: '4열 균등 카드',
      category: '비교 · 카드 · 전략',
      desc: '4가지 원칙·특징·핵심 요소를 깔끔하게 배치',
      wireframeSvg: wf('<rect x="10" y="8" width="44" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="22" height="40" rx="3" fill="currentColor" opacity="0.16"/><rect x="36" y="20" width="22" height="40" rx="3" fill="currentColor" opacity="0.16"/><rect x="62" y="20" width="22" height="40" rx="3" fill="currentColor" opacity="0.16"/><rect x="88" y="20" width="22" height="40" rx="3" fill="currentColor" opacity="0.16"/>'),
      createDefault: () => ({
        id: uid(), type: 'four_col', variant: 'default', transition: 'fade',
        kicker: 'FOUR PILLARS',
        title: '4가지 핵심 원칙',
        subtitle: '모든 실무 문서와 발표에 공통 적용하는 기준',
        cards: [
          { badge: '01', title: '단순함', body: '불필요한 장식을 덜어내고 핵심 결론만 명확히 보여줍니다.' },
          { badge: '02', title: '정확성', body: '실측 수치와 검증된 데이터 출처를 일관되게 명시합니다.' },
          { badge: '03', title: '확장성', body: '언제든 도형·표·그래프를 추가해 맞춤 수정할 수 있습니다.' },
          { badge: '04', title: '공유성', body: '별도 설치 없이 브라우저 파일 1개로 즉시 공유·발표합니다.' },
        ],
        notes: '4가지 핵심 가치나 구성 요소를 균등하게 전달할 때 활용합니다.',
      }),
    },
    {
      id: 'pros_cons',
      name: '장점 vs 단점 (Pros/Cons)',
      category: '비교 · 카드 · 전략',
      desc: '초록(장점) vs 코랄(리스크/유의점) 대비',
      wireframeSvg: wf('<rect x="10" y="8" width="48" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="48" height="30" rx="3" fill="#10b981" opacity="0.28"/><rect x="62" y="20" width="48" height="30" rx="3" fill="#ef4444" opacity="0.25"/><rect x="10" y="54" width="100" height="7" rx="2" fill="currentColor" opacity="0.2"/>'),
      createDefault: () => ({
        id: uid(), type: 'pros_cons', variant: 'default', transition: 'fade',
        kicker: 'PROS & CONS',
        title: '도입 장단점 및 리스크 검토',
        subtitle: '의사결정에 필요한 긍정 요인과 보완 대책 비교',
        prosTitle: '장점 · 기대 효과 (PROS)',
        prosItems: [
          '구독 비용 절감 및 빠른 도입 속도',
          'HTML 기반으로 어떤 기기에서도 동일한 디자인 유지',
          'AI 초안 생성과 자유로운 레이아웃 수정 동시 지원',
        ],
        consTitle: '유의점 · 리스크 (CONS)',
        consItems: [
          '초기 팀 내 사용 가이드 공유 및 적응 기간 필요',
          '고급 3D 애니메이션 등 데스크톱 전용 기능은 제한',
          '외부 이미지 사용 시 파일 용량 관리 필요',
        ],
        verdict: '종합 판단: 핵심 보고·발표 효율이 크게 상승하므로 1분기 파일럿 도입 후 확산을 권장합니다.',
        notes: '리스크에 대한 구체적 완화 방안을 함께 설명합니다.',
      }),
    },
    {
      id: 'pricing',
      name: '3단 옵션 / 요금 비교',
      category: '비교 · 카드 · 전략',
      desc: '중앙 추천안 강조 배지 + 가격/스펙 목록',
      wireframeSvg: wf('<rect x="10" y="8" width="44" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="22" width="30" height="38" rx="3" fill="currentColor" opacity="0.14"/><rect x="45" y="17" width="30" height="43" rx="3" fill="currentColor" opacity="0.3"/><rect x="80" y="22" width="30" height="38" rx="3" fill="currentColor" opacity="0.14"/>'),
      createDefault: () => ({
        id: uid(), type: 'pricing', variant: 'default', transition: 'fade',
        kicker: 'OPTIONS & PRICING',
        title: '추진 옵션 및 예산 비교',
        subtitle: '목표 범위와 예산 여건에 맞는 최적안을 선택하세요.',
        plans: [
          { name: '옵션 A · 기본형', price: '₩1,200만', desc: '핵심 기능 우선 도입', badge: '', recommended: false, features: ['필수 리포트 5종', '단일 부서 파일럿', '기본 교육 1회'] },
          { name: '옵션 B · 표준형', price: '₩2,400만', desc: '전사 확산 최적 균형안', badge: '추천', recommended: true, features: ['전체 레이아웃 30종', 'AI 자동 생성 연동', '클라우드·권한 통합', '전담 지원 3개월'] },
          { name: '옵션 C · 확장형', price: '₩4,100만', desc: '맞춤형 고도화 패키지', badge: '', recommended: false, features: ['전용 디자인 시스템', 'ERP·DB 실시간 연동', '맞춤형 보안 감사', '연간 유지보수 포함'] },
        ],
        notes: '예산 대비 효용이 가장 높은 중앙 추천안을 기준으로 논의합니다.',
      }),
    },
    {
      id: 'hero_image',
      name: '상단 대형 이미지 + 설명',
      category: '시각 · 프로세스 · 소개',
      desc: '시원한 와이드 사진과 하단 핵심 요약 바',
      wireframeSvg: wf('<rect x="10" y="8" width="100" height="34" rx="4" fill="currentColor" opacity="0.2"/><circle cx="28" cy="21" r="4" fill="currentColor" opacity="0.45"/><path d="M16 40l18-14 14 10 12-8 16 12z" fill="currentColor" opacity="0.4"/><rect x="10" y="48" width="52" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="57" width="90" height="4" rx="2" fill="currentColor" opacity="0.4"/>'),
      createDefault: () => ({
        id: uid(), type: 'hero_image', variant: 'default', transition: 'fade',
        kicker: 'VISUAL SHOWCASE',
        title: '현장 · 제품 와이드 쇼케이스',
        subtitle: '고해상도 사진, 공정도, 지도, 대시보드 캡처를 화면 가득 배치할 때 적합합니다.',
        imageUrl: '',
        caption: '클릭하거나 우측 패널에서 와이드 이미지를 업로드하세요.',
        notes: '이미지 중심으로 강한 시각적 인상을 남깁니다.',
      }),
    },
    {
      id: 'photo_grid',
      name: '3열 이미지 갤러리',
      category: '시각 · 프로세스 · 소개',
      desc: '3개의 개별 사진 프레임 + 각각의 제목/캡션',
      wireframeSvg: wf('<rect x="10" y="8" width="44" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="30" height="24" rx="3" fill="currentColor" opacity="0.2"/><rect x="45" y="20" width="30" height="24" rx="3" fill="currentColor" opacity="0.2"/><rect x="80" y="20" width="30" height="24" rx="3" fill="currentColor" opacity="0.2"/><rect x="10" y="48" width="24" height="4" rx="1.5" fill="currentColor" opacity="0.7"/><rect x="45" y="48" width="24" height="4" rx="1.5" fill="currentColor" opacity="0.7"/><rect x="80" y="48" width="24" height="4" rx="1.5" fill="currentColor" opacity="0.7"/>'),
      createDefault: () => ({
        id: uid(), type: 'photo_grid', variant: 'default', transition: 'fade',
        kicker: 'GALLERY',
        title: '주요 사례 · 이미지 갤러리',
        subtitle: '각 사진 프레임을 클릭해 개별 이미지를 업로드할 수 있습니다.',
        photos: [
          { imageUrl: '', title: '사례 01 · 현장 적용', caption: '핵심 설비 및 작업 환경 사진' },
          { imageUrl: '', title: '사례 02 · 개선 결과', caption: '개선 전후 비교 또는 시제품' },
          { imageUrl: '', title: '사례 03 · 운영 화면', caption: '모니터링 대시보드 캡처' },
        ],
        notes: '사진 3장을 나란히 비교하거나 사례를 소개할 때 유용합니다.',
      }),
    },
    {
      id: 'team',
      name: '인물 · 조직 · 역할 소개',
      category: '시각 · 프로세스 · 소개',
      desc: '아바타 이니셜·이름·역할·담당 업무 3열 카드',
      wireframeSvg: wf('<rect x="10" y="8" width="44" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="20" width="30" height="40" rx="3" fill="currentColor" opacity="0.14"/><circle cx="25" cy="32" r="6" fill="currentColor" opacity="0.5"/><rect x="45" y="20" width="30" height="40" rx="3" fill="currentColor" opacity="0.14"/><circle cx="60" cy="32" r="6" fill="currentColor" opacity="0.5"/><rect x="80" y="20" width="30" height="40" rx="3" fill="currentColor" opacity="0.14"/><circle cx="95" cy="32" r="6" fill="currentColor" opacity="0.5"/>'),
      createDefault: () => ({
        id: uid(), type: 'team', variant: 'default', transition: 'fade',
        kicker: 'PROJECT TEAM',
        title: '추진 조직 및 핵심 담당자',
        subtitle: '프로젝트 성공을 이끄는 R&R 구성',
        members: [
          { initials: 'PM', name: '홍길동 팀장', role: '총괄 책임 (PM)', bio: '일정·예산·의사결정 총괄 및 이해관계자 조율' },
          { initials: 'TE', name: '김철수 수석', role: '기술 · 공정 설계', bio: '요구사항 정의, 검증 시나리오 및 기술 리스크 관리' },
          { initials: 'DA', name: '이영희 매니저', role: '데이터 · 리포팅', bio: '실적 데이터 통합, KPI 시각화 및 결과 보고 담당' },
        ],
        notes: '담당자별 연락처나 협업 채널을 덧붙여 안내합니다.',
      }),
    },
    {
      id: 'faq',
      name: 'Q&A / 핵심 질문과 답변',
      category: '시각 · 프로세스 · 소개',
      desc: '예상 질문 3개와 명확한 답변 카드',
      wireframeSvg: wf('<rect x="10" y="8" width="44" height="6" rx="2" fill="currentColor" opacity="0.85"/><rect x="10" y="19" width="100" height="12" rx="3" fill="currentColor" opacity="0.16"/><rect x="10" y="34" width="100" height="12" rx="3" fill="currentColor" opacity="0.16"/><rect x="10" y="49" width="100" height="12" rx="3" fill="currentColor" opacity="0.16"/>'),
      createDefault: () => ({
        id: uid(), type: 'faq', variant: 'default', transition: 'fade',
        kicker: 'FAQ · Q&A',
        title: '자주 묻는 질문과 답변',
        subtitle: '검토 과정에서 예상되는 핵심 질문을 미리 정리했습니다.',
        qas: [
          { q: '기존 PowerPoint나 Excel 자료도 활용할 수 있나요?', a: '네, NewtOffice 안의 Excel 표나 Word 본문을 AI로 불러와 슬라이드로 변환하거나 직접 복사해 넣을 수 있습니다.' },
          { q: '발표자 PC에 프로그램 설치가 필요한가요?', a: '아니요. 단일 .html 파일로 저장되므로 크롬·엣지 등 웹 브라우저만 있으면 오프라인에서도 그대로 발표할 수 있습니다.' },
          { q: '나중에 텍스트나 그래프 수치를 수정할 수 있나요?', a: '네, 저장된 .html 파일 내부에 원본 구조가 함께 담겨 있어 다시 열면 모든 텍스트·도형·그래프를 손실 없이 재편집할 수 있습니다.' },
        ],
        notes: '사전 질의응답으로 회의 집중도를 높입니다.',
      }),
    },
  ];

  function getTypeDef(typeId) {
    return SLIDE_TYPES.find((t) => t.id === typeId) || SLIDE_TYPES[0];
  }

  function createSlide(typeId) {
    return getTypeDef(typeId).createDefault();
  }

  function getStarterTemplates() {
    return [
      {
        id: 'strategy',
        name: '사업 전략 · 임원 보고서',
        desc: '표지 → 임원 요약 → KPI → 차트 → SWOT → 로드맵 → 마무리 (7장)',
        theme: 'navy',
        build: () => ({
          title: '2027 사업 전략 임원 보고서',
          theme: 'navy',
          footer: '전략기획팀 · 대외비',
          showNumbers: true,
          slides: [
            createSlide('cover'),
            createSlide('exec_summary'),
            createSlide('kpi'),
            createSlide('chart'),
            createSlide('swot'),
            createSlide('timeline'),
            createSlide('closing'),
          ],
        }),
      },
      {
        id: 'engineering',
        name: '공정 · 기술 검토 발표',
        desc: '표지 → 목차 → 프로세스 → 비교표 → 이미지 설명 → 마무리 (6장)',
        theme: 'emerald',
        build: () => {
          const s0 = { ...createSlide('cover'), badge: 'TECHNICAL REVIEW', title: '공정 개선 및 기술 검토 보고', subtitle: '수율 향상·에너지 절감 설비 변경안 정량 평가', meta: '공정기술팀 · 2027.01' };
          const s2 = {
            ...createSlide('process'),
            kicker: 'PROCESS FLOW',
            title: '신규 정제 공정 흐름도',
            subtitle: '원료 전처리부터 고순도 회수까지 4단계 공정 구성',
            steps: [
              { num: '01', title: 'Feed 전처리', desc: '수분·불순물 1차 제거 및 예열(85°C)' },
              { num: '02', title: 'Flash 분리', desc: '저압 Flash 드럼에서 경질분 우선 분리' },
              { num: '03', title: '정밀 증류', desc: 'Reflux 비 최적화로 99.9% 이상 순도 확보' },
              { num: '04', title: '응축 · 회수', desc: 'Pinch 열교환 회수 및 저장 탱크 이송' },
            ],
          };
          const s3 = {
            ...createSlide('table'),
            kicker: 'TECH COMPARISON',
            title: '공정 대안별 기술·경제성 비교',
            headers: ['항목', '현행 공정', '안 A (부분 개선)', '안 B (최적화 추천)'],
            rows: [
              ['제품 순도', '99.5%', '99.8%', '99.95%'],
              ['Steam 사용량', '1.8 t/h', '1.5 t/h', '1.25 t/h'],
              ['예상 CAPEX', '-', '₩1.8억', '₩2.9억'],
              ['투자 회수(Payback)', '-', '2.4년', '1.9년'],
            ],
            highlightCol: 3,
          };
          return {
            title: '공정 개선 기술 검토 발표',
            theme: 'emerald',
            footer: '공정기술팀 기술 검토',
            showNumbers: true,
            slides: [s0, createSlide('agenda'), s2, s3, createSlide('image_split'), createSlide('closing')],
          };
        },
      },
      {
        id: 'weekly',
        name: '주간 / 월간 실적 보고',
        desc: '표지 → KPI → 차트 → 실행 과제 → 인용구 (5장)',
        theme: 'clean',
        build: () => ({
          title: '월간 핵심 실적 보고',
          theme: 'clean',
          footer: '월간 운영 리뷰',
          showNumbers: true,
          slides: [
            { ...createSlide('cover'), badge: 'MONTHLY REVIEW', title: '월간 핵심 실적 및 차월 계획', subtitle: '주요 지표 달성률과 우선 과제 진행 현황' },
            createSlide('kpi'),
            { ...createSlide('chart'), chartType: 'line', chartTitle: '월별 처리 건수 추이' },
            createSlide('checklist'),
            createSlide('closing'),
          ],
        }),
      },
      {
        id: 'comparison',
        name: '비교 분석 / 제안서',
        desc: '표지 → 2단 비교 → 비교표 → 3열 강점 → 마무리 (5장)',
        theme: 'coral',
        build: () => ({
          title: '대안 비교 및 도입 제안서',
          theme: 'coral',
          footer: '비교 분석 제안서',
          showNumbers: true,
          slides: [
            { ...createSlide('cover'), badge: 'PROPOSAL', title: '최적 대안 비교 및 도입 제안', subtitle: '비용·일정·품질을 종합한 실행 권장안' },
            createSlide('two_col'),
            createSlide('table'),
            createSlide('three_col'),
            createSlide('closing'),
          ],
        }),
      },
    ];
  }

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function renderChartSvg(slide, theme) {
    const type = slide.chartType || 'bar';
    const labels = Array.isArray(slide.labels) && slide.labels.length ? slide.labels : ['A', 'B', 'C', 'D'];
    const values = Array.isArray(slide.values) && slide.values.length ? slide.values.map((v) => Number(v) || 0) : [40, 65, 50, 80];
    const unit = slide.unit || '';
    const palette = theme.chartPalette || ['#1e3a5f', '#2563eb', '#0ea5e9', '#64748b'];
    const fg = slide.variant === 'inverted' ? theme.invText : theme.text;
    const muted = slide.variant === 'inverted' ? theme.invMuted : theme.muted;
    const gridCol = slide.variant === 'inverted' ? 'rgba(255,255,255,0.14)' : theme.border;

    const W = 620;
    const H = 340;
    const maxVal = Math.max(1, ...values.map((v) => Math.abs(v)));
    const hlIdx = (typeof slide.highlightIdx === 'number' && slide.highlightIdx >= 0 && slide.highlightIdx < values.length)
      ? slide.highlightIdx
      : -1;
    const mutedBarCol = slide.variant === 'inverted' ? 'rgba(148,163,184,0.34)' : '#cbd5e1';
    const barColor = (i) => (hlIdx >= 0 ? (i === hlIdx ? (theme.accent || palette[1] || '#2563eb') : mutedBarCol) : palette[i % palette.length]);

    if (type === 'donut') {
      const total = values.reduce((a, b) => a + Math.max(0, b), 0) || 1;
      const cx = 190;
      const cy = 170;
      const r = 112;
      const ir = 62;
      let a = -Math.PI / 2;
      let paths = '';
      let legend = '';
      values.forEach((v, i) => {
        const frac = Math.max(0, v) / total;
        const na = a + frac * Math.PI * 2;
        const x1 = cx + r * Math.cos(a), y1 = cy + r * Math.sin(a);
        const x2 = cx + r * Math.cos(na), y2 = cy + r * Math.sin(na);
        const ix1 = cx + ir * Math.cos(na), iy1 = cy + ir * Math.sin(na);
        const ix2 = cx + ir * Math.cos(a), iy2 = cy + ir * Math.sin(a);
        const large = frac > 0.5 ? 1 : 0;
        const col = barColor(i);
        const isHl = hlIdx === i;
        if (frac >= 0.999) {
          paths += `<circle cx="${cx}" cy="${cy}" r="${(r + ir) / 2}" fill="none" stroke="${col}" stroke-width="${r - ir}"/>`;
        } else if (frac > 0) {
          paths += `<path d="M ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} L ${ix1.toFixed(1)} ${iy1.toFixed(1)} A ${ir} ${ir} 0 ${large} 0 ${ix2.toFixed(1)} ${iy2.toFixed(1)} Z" fill="${col}"/>`;
        }
        const ly = 64 + i * 36;
        if (i < 7) {
          legend += `<rect x="348" y="${ly}" width="14" height="14" rx="4" fill="${col}"/>
            <text x="372" y="${ly + 12}" font-size="15" font-weight="${isHl ? '800' : '600'}" fill="${isHl ? theme.accent : fg}">${esc(labels[i] || '')}</text>
            <text x="595" y="${ly + 12}" font-size="15" font-weight="${isHl ? '800' : '700'}" text-anchor="end" fill="${isHl ? theme.accent : muted}">${v.toLocaleString()}${esc(unit)} (${Math.round(frac * 100)}%)</text>`;
        }
        a = na;
      });
      return `<svg viewBox="0 0 ${W} ${H}" class="ns-chart-svg">
        ${paths}
        <text x="${cx}" y="${cy - 4}" text-anchor="middle" font-size="13" font-weight="600" fill="${muted}">합계</text>
        <text x="${cx}" y="${cy + 22}" text-anchor="middle" font-size="24" font-weight="800" fill="${fg}">${Math.round(total).toLocaleString()}${esc(unit)}</text>
        ${legend}
      </svg>`;
    }

    if (type === 'hbar') {
      const padL = 132, padR = 76, padT = 26, padB = 22;
      const plotW = W - padL - padR;
      const rowH = Math.min(54, (H - padT - padB) / Math.max(1, values.length));
      const bh = Math.max(18, rowH * 0.56);
      let body = '';
      values.forEach((v, i) => {
        const y = padT + i * rowH + (rowH - bh) / 2;
        const bw = (Math.max(0, v) / maxVal) * plotW;
        const col = barColor(i);
        const isHl = hlIdx === i;
        body += `<text x="${padL - 12}" y="${(y + bh / 2 + 5).toFixed(1)}" font-size="14" font-weight="${isHl ? '800' : '600'}" text-anchor="end" fill="${isHl ? theme.accent : fg}">${esc(labels[i] || '')}</text>`;
        body += `<rect x="${padL}" y="${y.toFixed(1)}" width="${plotW}" height="${bh.toFixed(1)}" rx="6" fill="${gridCol}" opacity="0.35"/>`;
        body += `<rect x="${padL}" y="${y.toFixed(1)}" width="${Math.max(4, bw).toFixed(1)}" height="${bh.toFixed(1)}" rx="6" fill="${col}"/>`;
        body += `<text x="${(padL + bw + 10).toFixed(1)}" y="${(y + bh / 2 + 5).toFixed(1)}" font-size="14" font-weight="800" fill="${isHl ? theme.accent : fg}">${v.toLocaleString()}${esc(unit)}</text>`;
      });
      return `<svg viewBox="0 0 ${W} ${H}" class="ns-chart-svg">${body}</svg>`;
    }

    const padL = 58, padR = 24, padT = 34, padB = 48;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;
    let grid = '';
    for (let g = 0; g <= 4; g++) {
      const gy = padT + (plotH * g) / 4;
      const gv = Math.round(maxVal * (1 - g / 4));
      grid += `<line x1="${padL}" y1="${gy.toFixed(1)}" x2="${padL + plotW}" y2="${gy.toFixed(1)}" stroke="${gridCol}" stroke-dasharray="${g === 4 ? '' : '4 4'}"/>`;
      grid += `<text x="${padL - 10}" y="${(gy + 5).toFixed(1)}" font-size="12" text-anchor="end" fill="${muted}">${gv.toLocaleString()}</text>`;
    }

    if (type === 'line') {
      const step = values.length > 1 ? plotW / (values.length - 1) : plotW;
      const pts = values.map((v, i) => ({
        x: padL + i * step,
        y: padT + plotH - (Math.max(0, v) / maxVal) * plotH,
        v,
      }));
      const linePath = pts.map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ');
      const areaPath = `${linePath} L ${pts[pts.length - 1].x.toFixed(1)} ${(padT + plotH).toFixed(1)} L ${pts[0].x.toFixed(1)} ${(padT + plotH).toFixed(1)} Z`;
      const mainCol = palette[1] || palette[0];
      let dots = '';
      pts.forEach((p, i) => {
        dots += `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="6" fill="${mainCol}" stroke="${theme.surface}" stroke-width="3"/>`;
        dots += `<text x="${p.x.toFixed(1)}" y="${Math.max(18, p.y - 12).toFixed(1)}" font-size="14" font-weight="800" text-anchor="middle" fill="${fg}">${p.v.toLocaleString()}${esc(unit)}</text>`;
        dots += `<text x="${p.x.toFixed(1)}" y="${padT + plotH + 26}" font-size="14" font-weight="600" text-anchor="middle" fill="${muted}">${esc(labels[i] || '')}</text>`;
      });
      return `<svg viewBox="0 0 ${W} ${H}" class="ns-chart-svg">
        ${grid}
        <path d="${areaPath}" fill="${mainCol}" opacity="0.14"/>
        <path d="${linePath}" fill="none" stroke="${mainCol}" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/>
        ${dots}
      </svg>`;
    }

    // Default vertical bar
    const step = plotW / Math.max(1, values.length);
    const bw = Math.min(72, Math.max(24, step * 0.56));
    let bars = '';
    values.forEach((v, i) => {
      const bh = (Math.max(0, v) / maxVal) * plotH;
      const x = padL + i * step + (step - bw) / 2;
      const y = padT + plotH - bh;
      const col = barColor(i);
      const isHl = hlIdx === i;
      bars += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(4, bh).toFixed(1)}" rx="7" fill="${col}"/>`;
      bars += `<text x="${(x + bw / 2).toFixed(1)}" y="${Math.max(18, y - 10).toFixed(1)}" font-size="14" font-weight="800" text-anchor="middle" fill="${isHl ? theme.accent : fg}">${v.toLocaleString()}${esc(unit)}</text>`;
      bars += `<text x="${(x + bw / 2).toFixed(1)}" y="${padT + plotH + 26}" font-size="14" font-weight="${isHl ? '800' : '600'}" text-anchor="middle" fill="${isHl ? theme.accent : muted}">${esc(labels[i] || '')}</text>`;
    });
    return `<svg viewBox="0 0 ${W} ${H}" class="ns-chart-svg">${grid}${bars}</svg>`;
  }

  /* ==================== VECTOR SHAPE PRESETS (36) & SVG PATH ENGINE (v29) ==================== */
  const SHAPE_CATEGORIES = [
    '전체',
    '기본 도형',
    '다각형 · 별 · 배지',
    '블록 화살표 · 프로세스',
    '연결선 · 곡선 화살표',
    '말풍선 · 리본 · 곡선',
  ];

  function polyPts(n, startDeg = -90, rx = 50, ry = 50) {
    const out = [];
    for (let i = 0; i < n; i++) {
      const a = ((startDeg + (360 * i) / n) * Math.PI) / 180;
      out.push({ x: +(50 + rx * Math.cos(a)).toFixed(2), y: +(50 + ry * Math.sin(a)).toFixed(2) });
    }
    return out;
  }

  function starPts(spikes, innerR = 20, outerR = 50, startDeg = -90) {
    const out = [];
    for (let i = 0; i < spikes * 2; i++) {
      const r = i % 2 === 0 ? outerR : innerR;
      const a = ((startDeg + (180 * i) / spikes) * Math.PI) / 180;
      out.push({ x: +(50 + r * Math.cos(a)).toFixed(2), y: +(50 + r * Math.sin(a)).toFixed(2) });
    }
    return out;
  }

  const SHAPE_PRESETS = [
    // 기본 도형 (10)
    { id: 'rect', name: '사각형', category: '기본 도형', closed: true, smooth: false, defaultW: 260, defaultH: 140, defaultText: '도형', points: [{ x: 0, y: 0 }, { x: 100, y: 0 }, { x: 100, y: 100 }, { x: 0, y: 100 }] },
    { id: 'round_rect', name: '둥근 사각형', category: '기본 도형', closed: true, smooth: false, defaultW: 280, defaultH: 140, defaultText: '핵심 카드', points: [{ x: 10, y: 0, curve: true }, { x: 90, y: 0, curve: true }, { x: 100, y: 18, curve: true }, { x: 100, y: 82, curve: true }, { x: 90, y: 100, curve: true }, { x: 10, y: 100, curve: true }, { x: 0, y: 82, curve: true }, { x: 0, y: 18, curve: true }] },
    { id: 'snip_rect', name: '모서리 잘린 사각', category: '기본 도형', closed: true, smooth: false, defaultW: 270, defaultH: 140, defaultText: '포인트', points: [{ x: 12, y: 0 }, { x: 88, y: 0 }, { x: 100, y: 20 }, { x: 100, y: 100 }, { x: 0, y: 100 }, { x: 0, y: 20 }] },
    { id: 'pill', name: '캡슐 / 알약', category: '기본 도형', closed: true, smooth: false, defaultW: 240, defaultH: 76, defaultText: 'TAG', points: [{ x: 18, y: 0, curve: true }, { x: 82, y: 0, curve: true }, { x: 100, y: 50, curve: true }, { x: 82, y: 100, curve: true }, { x: 18, y: 100, curve: true }, { x: 0, y: 50, curve: true }] },
    { id: 'ellipse', name: '원 / 타원', category: '기본 도형', closed: true, smooth: true, defaultW: 170, defaultH: 170, defaultText: '핵심', points: polyPts(8, -90, 50, 50) },
    { id: 'triangle', name: '삼각형', category: '기본 도형', closed: true, smooth: false, defaultW: 200, defaultH: 170, defaultText: '핵심', points: [{ x: 50, y: 0 }, { x: 100, y: 100 }, { x: 0, y: 100 }] },
    { id: 'right_triangle', name: '직각삼각형', category: '기본 도형', closed: true, smooth: false, defaultW: 200, defaultH: 160, defaultText: '', points: [{ x: 0, y: 0 }, { x: 100, y: 100 }, { x: 0, y: 100 }] },
    { id: 'diamond', name: '마름모', category: '기본 도형', closed: true, smooth: false, defaultW: 190, defaultH: 160, defaultText: '판단', points: [{ x: 50, y: 0 }, { x: 100, y: 50 }, { x: 50, y: 100 }, { x: 0, y: 50 }] },
    { id: 'trapezoid', name: '사다리꼴', category: '기본 도형', closed: true, smooth: false, defaultW: 270, defaultH: 130, defaultText: '단계', points: [{ x: 18, y: 0 }, { x: 82, y: 0 }, { x: 100, y: 100 }, { x: 0, y: 100 }] },
    { id: 'parallelogram', name: '평행사변형', category: '기본 도형', closed: true, smooth: false, defaultW: 270, defaultH: 120, defaultText: '입력', points: [{ x: 18, y: 0 }, { x: 100, y: 0 }, { x: 82, y: 100 }, { x: 0, y: 100 }] },

    // 다각형 · 별 · 배지 (7)
    { id: 'pentagon', name: '오각형', category: '다각형 · 별 · 배지', closed: true, smooth: false, defaultW: 180, defaultH: 170, defaultText: '5각', points: polyPts(5) },
    { id: 'hexagon', name: '육각형', category: '다각형 · 별 · 배지', closed: true, smooth: false, defaultW: 200, defaultH: 170, defaultText: '핵심 축', points: polyPts(6, 0) },
    { id: 'octagon', name: '팔각형', category: '다각형 · 별 · 배지', closed: true, smooth: false, defaultW: 180, defaultH: 180, defaultText: '주의', points: polyPts(8, 22.5) },
    { id: 'star5', name: '별 (5각)', category: '다각형 · 별 · 배지', closed: true, smooth: false, defaultW: 170, defaultH: 170, defaultText: 'BEST', defaultBg: '#f59e0b', points: starPts(5, 20, 50) },
    { id: 'star8', name: '강조 배지 (8각)', category: '다각형 · 별 · 배지', closed: true, smooth: false, defaultW: 170, defaultH: 170, defaultText: 'NEW', defaultBg: '#ef4444', points: starPts(8, 34, 50) },
    { id: 'plus', name: '십자가 / 플러스', category: '다각형 · 별 · 배지', closed: true, smooth: false, defaultW: 140, defaultH: 140, defaultText: '', points: [{ x: 34, y: 0 }, { x: 66, y: 0 }, { x: 66, y: 34 }, { x: 100, y: 34 }, { x: 100, y: 66 }, { x: 66, y: 66 }, { x: 66, y: 100 }, { x: 34, y: 100 }, { x: 34, y: 66 }, { x: 0, y: 66 }, { x: 0, y: 34 }, { x: 34, y: 34 }] },
    { id: 'shield', name: '방패 / 보안', category: '다각형 · 별 · 배지', closed: true, smooth: false, defaultW: 160, defaultH: 180, defaultText: '보안', defaultBg: '#0f766e', points: [{ x: 50, y: 0 }, { x: 96, y: 16 }, { x: 92, y: 58 }, { x: 72, y: 84, curve: true }, { x: 50, y: 100, curve: true }, { x: 28, y: 84, curve: true }, { x: 8, y: 58 }, { x: 4, y: 16 }] },

    // 블록 화살표 · 프로세스 (8)
    { id: 'arrow_right', name: '오른쪽 화살표', category: '블록 화살표 · 프로세스', closed: true, smooth: false, defaultW: 250, defaultH: 96, defaultText: '다음 단계', points: [{ x: 0, y: 26 }, { x: 64, y: 26 }, { x: 64, y: 0 }, { x: 100, y: 50 }, { x: 64, y: 100 }, { x: 64, y: 74 }, { x: 0, y: 74 }] },
    { id: 'arrow_left', name: '왼쪽 화살표', category: '블록 화살표 · 프로세스', closed: true, smooth: false, defaultW: 250, defaultH: 96, defaultText: '이전', points: [{ x: 36, y: 0 }, { x: 36, y: 26 }, { x: 100, y: 26 }, { x: 100, y: 74 }, { x: 36, y: 74 }, { x: 36, y: 100 }, { x: 0, y: 50 }] },
    { id: 'arrow_up', name: '위쪽 화살표', category: '블록 화살표 · 프로세스', closed: true, smooth: false, defaultW: 110, defaultH: 190, defaultText: '성장', defaultBg: '#10b981', points: [{ x: 50, y: 0 }, { x: 100, y: 38 }, { x: 72, y: 38 }, { x: 72, y: 100 }, { x: 28, y: 100 }, { x: 28, y: 38 }, { x: 0, y: 38 }] },
    { id: 'arrow_down', name: '아래쪽 화살표', category: '블록 화살표 · 프로세스', closed: true, smooth: false, defaultW: 110, defaultH: 190, defaultText: '하락', defaultBg: '#ef4444', points: [{ x: 28, y: 0 }, { x: 72, y: 0 }, { x: 72, y: 62 }, { x: 100, y: 62 }, { x: 50, y: 100 }, { x: 0, y: 62 }, { x: 28, y: 62 }] },
    { id: 'arrow_double', name: '양방향 화살표', category: '블록 화살표 · 프로세스', closed: true, smooth: false, defaultW: 280, defaultH: 90, defaultText: '상호 연계', points: [{ x: 0, y: 50 }, { x: 22, y: 0 }, { x: 22, y: 28 }, { x: 78, y: 28 }, { x: 78, y: 0 }, { x: 100, y: 50 }, { x: 78, y: 100 }, { x: 78, y: 72 }, { x: 22, y: 72 }, { x: 22, y: 100 }] },
    { id: 'chevron', name: '셰브론 (프로세스)', category: '블록 화살표 · 프로세스', closed: true, smooth: false, defaultW: 260, defaultH: 100, defaultText: 'STEP 01', points: [{ x: 0, y: 0 }, { x: 82, y: 0 }, { x: 100, y: 50 }, { x: 82, y: 100 }, { x: 0, y: 100 }, { x: 18, y: 50 }] },
    { id: 'pentagon_arrow', name: '홈 오각형 (시작)', category: '블록 화살표 · 프로세스', closed: true, smooth: false, defaultW: 250, defaultH: 100, defaultText: '1단계 기획', points: [{ x: 0, y: 0 }, { x: 80, y: 0 }, { x: 100, y: 50 }, { x: 80, y: 100 }, { x: 0, y: 100 }] },
    { id: 'bent_arrow', name: '꺾인 화살표 (전환)', category: '블록 화살표 · 프로세스', closed: true, smooth: false, defaultW: 210, defaultH: 150, defaultText: '', points: [{ x: 0, y: 100 }, { x: 0, y: 24 }, { x: 64, y: 24 }, { x: 64, y: 0 }, { x: 100, y: 38 }, { x: 64, y: 76 }, { x: 64, y: 52 }, { x: 26, y: 52 }, { x: 26, y: 100 }] },

    // 연결선 · 곡선 화살표 (5, open paths)
    { id: 'line_arrow', name: '직선 화살표', category: '연결선 · 곡선 화살표', closed: false, smooth: false, arrowStart: false, arrowEnd: true, defaultW: 260, defaultH: 40, defaultText: '', points: [{ x: 0, y: 50 }, { x: 100, y: 50 }] },
    { id: 'line_double', name: '양끝 화살표 선', category: '연결선 · 곡선 화살표', closed: false, smooth: false, arrowStart: true, arrowEnd: true, defaultW: 280, defaultH: 40, defaultText: '', points: [{ x: 0, y: 50 }, { x: 100, y: 50 }] },
    { id: 'elbow_arrow', name: '꺾인 연결 화살표', category: '연결선 · 곡선 화살표', closed: false, smooth: false, arrowStart: false, arrowEnd: true, defaultW: 220, defaultH: 140, defaultText: '', points: [{ x: 0, y: 12 }, { x: 50, y: 12 }, { x: 50, y: 88 }, { x: 100, y: 88 }] },
    { id: 'curve_arrow', name: '곡선 화살표', category: '연결선 · 곡선 화살표', closed: false, smooth: true, arrowStart: false, arrowEnd: true, defaultW: 260, defaultH: 140, defaultText: '', points: [{ x: 0, y: 88 }, { x: 34, y: 18 }, { x: 72, y: 14 }, { x: 100, y: 66 }] },
    { id: 'brace_right', name: '중괄호 (묶음)', category: '연결선 · 곡선 화살표', closed: false, smooth: true, arrowStart: false, arrowEnd: false, defaultW: 64, defaultH: 220, defaultText: '', points: [{ x: 10, y: 0 }, { x: 54, y: 12 }, { x: 52, y: 38 }, { x: 96, y: 50 }, { x: 52, y: 62 }, { x: 54, y: 88 }, { x: 10, y: 100 }] },

    // 말풍선 · 리본 · 곡선 (6)
    { id: 'callout_rect', name: '말풍선 (하단 꼬리)', category: '말풍선 · 리본 · 곡선', closed: true, smooth: false, defaultW: 280, defaultH: 140, defaultText: '핵심 코멘트', defaultBg: '#fef3c7', defaultColor: '#1e293b', points: [{ x: 0, y: 0 }, { x: 100, y: 0 }, { x: 100, y: 74 }, { x: 40, y: 74 }, { x: 24, y: 100 }, { x: 22, y: 74 }, { x: 0, y: 74 }] },
    { id: 'callout_left', name: '말풍선 (좌측 꼬리)', category: '말풍선 · 리본 · 곡선', closed: true, smooth: false, defaultW: 280, defaultH: 120, defaultText: '참고 의견', defaultBg: '#e0f2fe', defaultColor: '#0f172a', points: [{ x: 14, y: 0 }, { x: 100, y: 0 }, { x: 100, y: 100 }, { x: 14, y: 100 }, { x: 14, y: 64 }, { x: 0, y: 50 }, { x: 14, y: 36 }] },
    { id: 'ribbon_banner', name: '리본 배너', category: '말풍선 · 리본 · 곡선', closed: true, smooth: false, defaultW: 320, defaultH: 88, defaultText: 'SUMMARY', points: [{ x: 0, y: 0 }, { x: 100, y: 0 }, { x: 92, y: 50 }, { x: 100, y: 100 }, { x: 0, y: 100 }, { x: 8, y: 50 }] },
    { id: 'bookmark', name: '북마크 / 라벨', category: '말풍선 · 리본 · 곡선', closed: true, smooth: false, defaultW: 130, defaultH: 190, defaultText: '01', points: [{ x: 0, y: 0 }, { x: 100, y: 0 }, { x: 100, y: 100 }, { x: 50, y: 78 }, { x: 0, y: 100 }] },
    { id: 'blob', name: '유기적 곡선 (블롭)', category: '말풍선 · 리본 · 곡선', closed: true, smooth: true, defaultW: 220, defaultH: 200, defaultText: '강조', defaultBg: '#6366f1', points: [{ x: 50, y: 4 }, { x: 86, y: 16 }, { x: 96, y: 52 }, { x: 80, y: 86 }, { x: 46, y: 96 }, { x: 12, y: 78 }, { x: 6, y: 42 }, { x: 22, y: 12 }] },
    { id: 'wave_card', name: '웨이브 배너', category: '말풍선 · 리본 · 곡선', closed: true, smooth: true, defaultW: 340, defaultH: 130, defaultText: '핵심 메시지', defaultBg: '#0ea5e9', points: [{ x: 0, y: 14 }, { x: 32, y: 0 }, { x: 68, y: 24 }, { x: 100, y: 8 }, { x: 100, y: 90 }, { x: 66, y: 100 }, { x: 32, y: 80 }, { x: 0, y: 94 }] },
  ];

  function getShapePreset(id) {
    return SHAPE_PRESETS.find((s) => s.id === id) || SHAPE_PRESETS[0];
  }

  function buildShapePathD(points, w, h, closed = true, globalSmooth = false) {
    const pts = Array.isArray(points) && points.length ? points : SHAPE_PRESETS[0].points;
    const n = pts.length;
    if (n === 1) {
      const px = ((pts[0].x || 0) * w) / 100;
      const py = ((pts[0].y || 0) * h) / 100;
      return `M ${px.toFixed(1)} ${py.toFixed(1)}`;
    }
    const pxPts = pts.map((p) => ({
      x: ((Number(p.x) || 0) * w) / 100,
      y: ((Number(p.y) || 0) * h) / 100,
      curve: Boolean(p.curve),
    }));
    const getPt = (idx) => {
      if (closed) return pxPts[((idx % n) + n) % n];
      return pxPts[Math.max(0, Math.min(n - 1, idx))];
    };
    let d = `M ${pxPts[0].x.toFixed(1)} ${pxPts[0].y.toFixed(1)}`;
    const segCount = closed ? n : n - 1;
    for (let i = 0; i < segCount; i++) {
      const p1 = getPt(i);
      const p2 = getPt(i + 1);
      const useCurve = globalSmooth || p1.curve || p2.curve;
      if (!useCurve) {
        d += ` L ${p2.x.toFixed(1)} ${p2.y.toFixed(1)}`;
      } else {
        const p0 = getPt(i - 1);
        const p3 = getPt(i + 2);
        const c1x = p1.x + (p2.x - p0.x) / 6;
        const c1y = p1.y + (p2.y - p0.y) / 6;
        const c2x = p2.x - (p3.x - p1.x) / 6;
        const c2y = p2.y - (p3.y - p1.y) / 6;
        d += ` C ${c1x.toFixed(1)} ${c1y.toFixed(1)}, ${c2x.toFixed(1)} ${c2y.toFixed(1)}, ${p2.x.toFixed(1)} ${p2.y.toFixed(1)}`;
      }
    }
    if (closed) d += ' Z';
    return d;
  }

  function buildArrowHeadSvg(pFrom, pTo, strokeColor, size = 14) {
    if (!pFrom || !pTo) return '';
    const dx = pTo.x - pFrom.x;
    const dy = pTo.y - pFrom.y;
    const len = Math.hypot(dx, dy);
    if (len < 0.001) return '';
    const ux = dx / len;
    const uy = dy / len;
    const bx = pTo.x - ux * size;
    const by = pTo.y - uy * size;
    const px = -uy * (size * 0.56);
    const py = ux * (size * 0.56);
    const pts = `${pTo.x.toFixed(1)},${pTo.y.toFixed(1)} ${(bx + px).toFixed(1)},${(by + py).toFixed(1)} ${(bx - px).toFixed(1)},${(by - py).toFixed(1)}`;
    return `<polygon points="${pts}" fill="${esc(strokeColor)}"/>`;
  }

  function convertLegacyToShapePoints(item) {
    const t = item?.type || 'rect';
    if (t === 'circle') {
      const p = getShapePreset('ellipse');
      return { points: p.points.map((x) => ({ ...x })), closed: true, smooth: true, arrowStart: false, arrowEnd: false };
    }
    if (t === 'roundRect') {
      const p = getShapePreset('round_rect');
      return { points: p.points.map((x) => ({ ...x })), closed: true, smooth: false, arrowStart: false, arrowEnd: false };
    }
    if (t === 'arrow') {
      const p = getShapePreset('arrow_right');
      return { points: p.points.map((x) => ({ ...x })), closed: true, smooth: false, arrowStart: false, arrowEnd: false };
    }
    if (t === 'callout') {
      const p = getShapePreset('callout_rect');
      return { points: p.points.map((x) => ({ ...x })), closed: true, smooth: false, arrowStart: false, arrowEnd: false };
    }
    if (t === 'line') {
      return { points: [{ x: 0, y: 50 }, { x: 100, y: 50 }], closed: false, smooth: false, arrowStart: false, arrowEnd: false };
    }
    const p = getShapePreset('rect');
    return { points: p.points.map((x) => ({ ...x })), closed: true, smooth: false, arrowStart: false, arrowEnd: false };
  }

  function renderShapePreviewSvg(preset) {
    const W = 68, H = 46;
    const scale = Math.min(54 / Math.max(40, preset.defaultW || 100), 34 / Math.max(30, preset.defaultH || 100));
    const sw = Math.max(22, Math.round((preset.defaultW || 100) * scale));
    const sh = Math.max(14, Math.round((preset.defaultH || 100) * scale));
    const ox = Math.round((W - sw) / 2);
    const oy = Math.round((H - sh) / 2);
    const d = buildShapePathD(preset.points, sw, sh, preset.closed !== false, Boolean(preset.smooth));
    const isOpen = preset.closed === false;
    const col = preset.defaultBg || (isOpen ? '#2563eb' : '#4f46e5');
    let heads = '';
    if (isOpen && preset.points.length >= 2) {
      const px = preset.points.map((p) => ({ x: (p.x * sw) / 100, y: (p.y * sh) / 100 }));
      if (preset.arrowEnd) heads += buildArrowHeadSvg(px[px.length - 2], px[px.length - 1], col, 8);
      if (preset.arrowStart) heads += buildArrowHeadSvg(px[1], px[0], col, 8);
    }
    return `<svg viewBox="0 0 ${W} ${H}" class="hs-shape-prev-svg" aria-hidden="true"><g transform="translate(${ox},${oy})"><path d="${d}" fill="${isOpen ? 'none' : col}" fill-opacity="${isOpen ? '0' : '0.16'}" stroke="${col}" stroke-width="${isOpen ? 2.5 : 1.8}" stroke-linejoin="round" stroke-linecap="round"/>${heads}</g></svg>`;
  }

  /* ==================== 48 MINIMAL UNIFORM-STROKE VECTOR ICONS (v30) ==================== */
  const ICON_CATEGORIES = [
    '전체',
    '비즈니스 · 전략',
    '데이터 · 성장',
    '기술 · AI',
    '프로세스 · 체크',
    '사람 · 소통',
  ];

  const ICON_PRESETS = [
    // 비즈니스 · 전략 (10)
    { id: 'target', name: '목표', category: '비즈니스 · 전략', paths: '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1.5"/>' },
    { id: 'briefcase', name: '비즈니스', category: '비즈니스 · 전략', paths: '<rect x="3" y="7" width="18" height="13" rx="2"/><path d="M8 7V5a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/><path d="M3 13h18"/>' },
    { id: 'award', name: '수상/성과', category: '비즈니스 · 전략', paths: '<circle cx="12" cy="8" r="5"/><path d="M9 12.5 7 21l5-3 5 3-2-8.5"/>' },
    { id: 'compass', name: '방향성', category: '비즈니스 · 전략', paths: '<circle cx="12" cy="12" r="9"/><polygon points="15.5 8.5 13.5 13.5 8.5 15.5 10.5 10.5 15.5 8.5"/>' },
    { id: 'flag', name: '마일스톤', category: '비즈니스 · 전략', paths: '<path d="M5 21V4h11l-2 4 2 4H5"/>' },
    { id: 'globe', name: '글로벌', category: '비즈니스 · 전략', paths: '<circle cx="12" cy="12" r="9"/><path d="M3 12h18"/><path d="M12 3a14 14 0 0 1 0 18a14 14 0 0 1 0-18"/>' },
    { id: 'building', name: '기업/조직', category: '비즈니스 · 전략', paths: '<rect x="4" y="3" width="16" height="18" rx="1"/><path d="M9 7h2M13 7h2M9 11h2M13 11h2M9 15h2M13 15h2M10 21v-3h4v3"/>' },
    { id: 'scale', name: '균형/비교', category: '비즈니스 · 전략', paths: '<path d="M12 3v18M5 7h14M7 7l-3 7h6zM17 7l-3 7h6zM8 21h8"/>' },
    { id: 'gem', name: '가치', category: '비즈니스 · 전략', paths: '<polygon points="6 3 18 3 22 9 12 21 2 9"/><path d="M2 9h20"/>' },
    { id: 'lightbulb', name: '아이디어', category: '비즈니스 · 전략', paths: '<path d="M9 18h6M10 22h4M12 2a7 7 0 0 0-4 12.7c.7.6 1 1.4 1 2.3h6c0-.9.3-1.7 1-2.3A7 7 0 0 0 12 2z"/>' },

    // 데이터 · 성장 (10)
    { id: 'trending_up', name: '성장 추이', category: '데이터 · 성장', paths: '<polyline points="3 17 9 11 13 15 21 7"/><polyline points="15 7 21 7 21 13"/>' },
    { id: 'trending_down', name: '감소/절감', category: '데이터 · 성장', paths: '<polyline points="3 7 9 13 13 9 21 17"/><polyline points="15 17 21 17 21 11"/>' },
    { id: 'bar_chart', name: '막대 차트', category: '데이터 · 성장', paths: '<path d="M4 20h16"/><rect x="6" y="11" width="3" height="7"/><rect x="11" y="6" width="3" height="12"/><rect x="16" y="13" width="3" height="5"/>' },
    { id: 'pie_chart', name: '비중 분석', category: '데이터 · 성장', paths: '<path d="M21 12A9 9 0 1 1 12 3v9z"/><path d="M12 3a9 9 0 0 1 9 9h-9z"/>' },
    { id: 'dollar', name: '매출/수익', category: '데이터 · 성장', paths: '<path d="M12 2v20M17 6H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/>' },
    { id: 'wallet', name: '예산/비용', category: '데이터 · 성장', paths: '<rect x="3" y="6" width="18" height="14" rx="2"/><path d="M3 10h18M16 14h2"/>' },
    { id: 'activity', name: '모니터링', category: '데이터 · 성장', paths: '<polyline points="2 12 6 12 9 4 14 20 17 12 22 12"/>' },
    { id: 'percent', name: '비율/%', category: '데이터 · 성장', paths: '<line x1="19" y1="5" x2="5" y2="19"/><circle cx="7" cy="7" r="2.5"/><circle cx="17" cy="17" r="2.5"/>' },
    { id: 'gauge', name: '달성률', category: '데이터 · 성장', paths: '<path d="M4 17a8 8 0 1 1 16 0"/><path d="M12 13l4-4"/><circle cx="12" cy="13" r="1.5"/>' },
    { id: 'trophy', name: '1위/달성', category: '데이터 · 성장', paths: '<path d="M6 4h12v5a6 6 0 0 1-12 0zM6 6H3v3a3 3 0 0 0 3 3M18 6h3v3a3 3 0 0 1-3 3M12 15v5M8 20h8"/>' },

    // 기술 · AI (10)
    { id: 'rocket', name: '도약/런칭', category: '기술 · AI', paths: '<path d="M12 3c4 2 6 6 6 11l-3 2v3l-3-2-3 2v-3l-3-2c0-5 2-9 6-11z"/><circle cx="12" cy="10" r="1.5"/>' },
    { id: 'sparkles', name: 'AI/혁신', category: '기술 · AI', paths: '<path d="M12 3l2 5 5 2-5 2-2 5-2-5-5-2 5-2z"/><path d="M19 16l.8 2.2L22 19l-2.2.8L19 22l-.8-2.2L16 19l2.2-.8z"/>' },
    { id: 'cpu', name: '엔진/반도체', category: '기술 · AI', paths: '<rect x="6" y="6" width="12" height="12" rx="2"/><rect x="9" y="9" width="6" height="6"/><path d="M9 2v4M15 2v4M9 18v4M15 18v4M2 9h4M2 15h4M18 9h4M18 15h4"/>' },
    { id: 'database', name: '데이터베이스', category: '기술 · AI', paths: '<ellipse cx="12" cy="5" rx="8" ry="3"/><path d="M4 5v14c0 1.7 3.6 3 8 3s8-1.3 8-3V5"/><path d="M4 12c0 1.7 3.6 3 8 3s8-1.3 8-3"/>' },
    { id: 'cloud', name: '클라우드', category: '기술 · AI', paths: '<path d="M18 19H7a4 4 0 0 1-.8-7.9A6 6 0 0 1 17.8 9a4.5 4.5 0 0 1 .2 10z"/>' },
    { id: 'shield_check', name: '보안/인증', category: '기술 · AI', paths: '<path d="M12 3l7 3v5c0 5-3 8.5-7 10-4-1.5-7-5-7-10V6z"/><polyline points="9 12 11 14 15 10"/>' },
    { id: 'lock', name: '잠금/기밀', category: '기술 · AI', paths: '<rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/>' },
    { id: 'zap', name: '속도/자동화', category: '기술 · AI', paths: '<polygon points="13 2 4 14 11 14 10 22 20 10 13 10 13 2"/>' },
    { id: 'code', name: '개발/코드', category: '기술 · AI', paths: '<polyline points="8 7 3 12 8 17"/><polyline points="16 7 21 12 16 17"/><line x1="14" y1="5" x2="10" y2="19"/>' },
    { id: 'layers', name: '아키텍처', category: '기술 · AI', paths: '<polygon points="12 3 21 8 12 13 3 8"/><polyline points="3 12.5 12 17.5 21 12.5"/><polyline points="3 16.5 12 21.5 21 16.5"/>' },

    // 프로세스 · 체크 (10)
    { id: 'check_circle', name: '완료/승인', category: '프로세스 · 체크', paths: '<circle cx="12" cy="12" r="9"/><polyline points="8.5 12.5 11 15 16 9.5"/>' },
    { id: 'alert_triangle', name: '리스크/주의', category: '프로세스 · 체크', paths: '<path d="M12 3L2 20h20z"/><line x1="12" y1="9" x2="12" y2="14"/><circle cx="12" cy="17" r=".8"/>' },
    { id: 'clock', name: '시간/일정', category: '프로세스 · 체크', paths: '<circle cx="12" cy="12" r="9"/><polyline points="12 7 12 12 15.5 14"/>' },
    { id: 'calendar', name: '로드맵', category: '프로세스 · 체크', paths: '<rect x="3" y="5" width="18" height="16" rx="2"/><line x1="8" y1="3" x2="8" y2="7"/><line x1="16" y1="3" x2="16" y2="7"/><line x1="3" y1="10" x2="21" y2="10"/>' },
    { id: 'settings', name: '운영/설정', category: '프로세스 · 체크', paths: '<circle cx="12" cy="12" r="3"/><circle cx="12" cy="12" r="8" stroke-dasharray="3 3"/>' },
    { id: 'refresh', name: '순환/개선', category: '프로세스 · 체크', paths: '<path d="M4 12a8 8 0 0 1 13.7-5.6L20 9"/><polyline points="20 4 20 9 15 9"/><path d="M20 12a8 8 0 0 1-13.7 5.6L4 15"/><polyline points="4 20 4 15 9 15"/>' },
    { id: 'search', name: '진단/분석', category: '프로세스 · 체크', paths: '<circle cx="11" cy="11" r="7"/><line x1="20" y1="20" x2="16" y2="16"/>' },
    { id: 'file_text', name: '보고서/문서', category: '프로세스 · 체크', paths: '<path d="M6 3h9l4 4v14H6z"/><polyline points="15 3 15 7 19 7"/><line x1="9" y1="12" x2="16" y2="12"/><line x1="9" y1="16" x2="16" y2="16"/>' },
    { id: 'wrench', name: '유지보수', category: '프로세스 · 체크', paths: '<path d="M14.7 6.3a4 4 0 0 0-5.4 5.4L4 17l3 3 5.3-5.3a4 4 0 0 0 5.4-5.4l-2.3 2.3-2.4-.6-.6-2.4z"/>' },
    { id: 'list_checks', name: '체크리스트', category: '프로세스 · 체크', paths: '<polyline points="3 7 5 9 8 5"/><line x1="11" y1="7" x2="21" y2="7"/><polyline points="3 14 5 16 8 12"/><line x1="11" y1="14" x2="21" y2="14"/><line x1="11" y1="19" x2="21" y2="19"/>' },

    // 사람 · 소통 (8)
    { id: 'users', name: '팀/조직', category: '사람 · 소통', paths: '<circle cx="9" cy="8" r="3.5"/><path d="M3 20a6 6 0 0 1 12 0"/><circle cx="17" cy="9" r="2.5"/><path d="M16 14a4.5 4.5 0 0 1 5 4.5"/>' },
    { id: 'user_check', name: '고객/승인자', category: '사람 · 소통', paths: '<circle cx="9" cy="8" r="3.5"/><path d="M3 20a6 6 0 0 1 12 0"/><polyline points="16 12 18 14 22 10"/>' },
    { id: 'message', name: '의견/피드백', category: '사람 · 소통', paths: '<path d="M4 5h16v11H9l-5 4z"/>' },
    { id: 'mail', name: '문의/연락', category: '사람 · 소통', paths: '<rect x="3" y="5" width="18" height="14" rx="2"/><polyline points="3 7 12 13 21 7"/>' },
    { id: 'megaphone', name: '발표/마케팅', category: '사람 · 소통', paths: '<path d="M4 11v2a1 1 0 0 0 1 1h3l9 4V6L8 10H5a1 1 0 0 0-1 1z"/><path d="M8 14l1 6"/>' },
    { id: 'thumbs_up', name: '추천/긍정', category: '사람 · 소통', paths: '<path d="M7 11v9H4v-9zM7 11l4-7a2 2 0 0 1 3 1.8V10h5a2 2 0 0 1 2 2.3l-1 6A2 2 0 0 1 18 20H7"/>' },
    { id: 'star_icon', name: '핵심/만족', category: '사람 · 소통', paths: '<polygon points="12 2.5 15 9 22 9.5 16.5 14 18.2 21 12 17.3 5.8 21 7.5 14 2 9.5 9 9"/>' },
    { id: 'heart', name: 'ESG/가치', category: '사람 · 소통', paths: '<path d="M12 20s-7-4.5-9-9a5 5 0 0 1 9-3 5 5 0 0 1 9 3c-2 4.5-9 9-9 9z"/>' },
  ];

  function renderIconSvg(iconId, color = 'currentColor') {
    const ic = ICON_PRESETS.find((x) => x.id === iconId) || ICON_PRESETS[0];
    return `<svg viewBox="0 0 24 24" fill="none" stroke="${esc(color)}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="ns-vec-icon" aria-hidden="true">${ic.paths}</svg>`;
  }

  root.NewtHtmlSlidesCatalog = {
    THEMES,
    hexToHsl,
    hslToHex,
    contrastTextForBg,
    generateHarmonicTheme,
    resolveDeckTheme,
    CATEGORIES,
    SLIDE_TYPES,
    getTypeDef,
    createSlide,
    getStarterTemplates,
    renderChartSvg,
    SHAPE_CATEGORIES,
    SHAPE_PRESETS,
    getShapePreset,
    buildShapePathD,
    buildArrowHeadSvg,
    convertLegacyToShapePoints,
    renderShapePreviewSvg,
    ICON_CATEGORIES,
    ICON_PRESETS,
    renderIconSvg,
  };
})(typeof window !== 'undefined' ? window : globalThis);
