const pptxgen = require("pptxgenjs");

// ─── Glassmorphism Palette ───
// 다크 베이스 위에 컬러풀한 오브들이 떠 있고, 그 위에 반투명 유리 카드
const C = {
  bgDeep:     "0A0E27",   // 가장 깊은 베이스 (좌상)
  bgMid:      "1A1B3A",   // 미드톤
  bgEdge:     "2D1B4E",   // 보라끼 (우하)
  // 배경 블롭 (컬러풀한 광원)
  blobPurple: "7B2FFF",
  blobCyan:   "00D9FF",
  blobPink:   "FF3D9A",
  blobBlue:   "2D7FFF",
  blobTeal:   "00E5C7",
  blobOrange: "FF7847",
  // 유리 & 텍스트
  glass:      "FFFFFF",
  glassEdge:  "FFFFFF",
  textMain:   "FFFFFF",
  textSub:    "C5CAE9",
  textMute:   "8B92C7",
  accent:     "00E5C7",
  accent2:    "FF3D9A",
};

const FONT = "Malgun Gothic";
const FONT_BOLD = "Malgun Gothic";

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title  = "하나투어 AI 트립 플래너 — Glassmorphism Edition";
pres.author = "하나투어";

// ─── 공통 헬퍼 ───
// 배경: 다크 그라데이션 느낌 + 떠있는 컬러 블롭들
function paintBackdrop(sl, palette = "default") {
  // 베이스 (가장 어두운 색)
  sl.background = { color: C.bgDeep };

  // 미드톤 큰 사각 오버레이 (좌상 → 우하 그라데이션 느낌)
  sl.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 2.5, w: 10, h: 3.2,
    fill: { color: C.bgMid, transparency: 40 },
    line: { color: C.bgMid, transparency: 100 }
  });
  sl.addShape(pres.shapes.RECTANGLE, {
    x: 5, y: 0, w: 5, h: 5.625,
    fill: { color: C.bgEdge, transparency: 55 },
    line: { color: C.bgEdge, transparency: 100 }
  });

  // 컬러 블롭 (광원 시뮬레이션) — 큼직하고 투명도 높게
  const blobs = palette === "title" ? [
    { x: -1.5, y: -1.5, w: 5.5, h: 5.5, c: C.blobPurple, t: 60 },
    { x: 6.5,  y: -1.0, w: 5.0, h: 5.0, c: C.blobCyan,   t: 65 },
    { x: 3.0,  y: 3.5,  w: 4.5, h: 4.5, c: C.blobPink,   t: 75 },
    { x: 7.5,  y: 3.0,  w: 3.5, h: 3.5, c: C.blobBlue,   t: 70 },
  ] : palette === "warm" ? [
    { x: -1.0, y: -1.0, w: 4.5, h: 4.5, c: C.blobOrange, t: 70 },
    { x: 7.0,  y: -1.5, w: 5.0, h: 5.0, c: C.blobPink,   t: 65 },
    { x: 4.0,  y: 3.5,  w: 4.5, h: 4.5, c: C.blobPurple, t: 72 },
    { x: 8.0,  y: 3.0,  w: 3.5, h: 3.5, c: C.blobBlue,   t: 70 },
  ] : palette === "cool" ? [
    { x: -1.2, y: -1.2, w: 5.0, h: 5.0, c: C.blobBlue,   t: 65 },
    { x: 6.8,  y: -1.0, w: 4.5, h: 4.5, c: C.blobTeal,   t: 70 },
    { x: 2.5,  y: 3.2,  w: 4.5, h: 4.5, c: C.blobPurple, t: 75 },
    { x: 7.5,  y: 3.5,  w: 3.5, h: 3.5, c: C.blobCyan,   t: 70 },
  ] : palette === "data" ? [
    { x: -1.0, y: -1.0, w: 4.5, h: 4.5, c: C.blobCyan,   t: 68 },
    { x: 6.5,  y: -1.5, w: 5.0, h: 5.0, c: C.blobPurple, t: 65 },
    { x: 3.5,  y: 3.5,  w: 4.0, h: 4.0, c: C.blobPink,   t: 75 },
    { x: 8.0,  y: 3.0,  w: 3.5, h: 3.5, c: C.blobTeal,   t: 70 },
  ] : [
    { x: -1.0, y: -1.0, w: 4.5, h: 4.5, c: C.blobPurple, t: 65 },
    { x: 7.0,  y: -1.0, w: 4.5, h: 4.5, c: C.blobCyan,   t: 70 },
    { x: 3.0,  y: 3.5,  w: 4.5, h: 4.5, c: C.blobPink,   t: 75 },
    { x: 7.5,  y: 3.0,  w: 3.5, h: 3.5, c: C.blobBlue,   t: 70 },
  ];

  blobs.forEach(b => {
    sl.addShape(pres.shapes.OVAL, {
      x: b.x, y: b.y, w: b.w, h: b.h,
      fill: { color: b.c, transparency: b.t },
      line: { color: b.c, transparency: 100 }
    });
  });
}

// 글라스 카드 (반투명 흰색 + 미세한 흰 테두리 + 부드러운 그림자)
function glassCard(sl, x, y, w, h, opts = {}) {
  const trans = opts.transparency ?? 82;
  // 그림자용 어두운 레이어 (살짝 큰 사이즈)
  sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: x + 0.04, y: y + 0.06, w, h,
    fill: { color: "000000", transparency: 75 },
    line: { color: "000000", transparency: 100 },
    rectRadius: 0.18
  });
  // 메인 글라스
  sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x, y, w, h,
    fill: { color: C.glass, transparency: trans },
    line: { color: C.glassEdge, transparency: 65, width: 0.75 },
    rectRadius: 0.18
  });
}

// 작은 알약형 칩
function chip(sl, x, y, w, h, label, fillColor, textColor = C.textMain, fontSize = 10) {
  sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x, y, w, h,
    fill: { color: fillColor, transparency: 35 },
    line: { color: fillColor, transparency: 30, width: 0.5 },
    rectRadius: 0.08
  });
  sl.addText(label, {
    x, y, w, h,
    fontSize, bold: true, color: textColor,
    align: "center", valign: "middle", margin: 0,
    fontFace: FONT_BOLD
  });
}

// ═══════════════════════════════════════════════
// SLIDE 1 — TITLE
// ═══════════════════════════════════════════════
{
  const sl = pres.addSlide();
  paintBackdrop(sl, "title");

  // 브랜드 칩
  chip(sl, 0.7, 0.65, 1.7, 0.34, "HANATOUR", C.blobCyan, C.textMain, 10);

  // 메인 타이틀 (글라스 카드 위에)
  glassCard(sl, 0.7, 1.2, 8.6, 2.4, { transparency: 85 });

  sl.addText("AI 트립 플래너", {
    x: 1.0, y: 1.45, w: 8.0, h: 1.1,
    fontSize: 56, bold: true, color: C.textMain,
    align: "left", valign: "middle",
    fontFace: FONT_BOLD, charSpacing: 1, margin: 0
  });
  sl.addText("고객 여행계획 기반  ·  맞춤 패키지 자동 생성 서비스", {
    x: 1.0, y: 2.55, w: 8.0, h: 0.45,
    fontSize: 17, color: C.textSub, align: "left",
    fontFace: FONT, margin: 0
  });
  // 액센트 라인
  sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: 1.0, y: 3.12, w: 1.2, h: 0.06,
    fill: { color: C.accent }, line: { color: C.accent },
    rectRadius: 0.03
  });
  sl.addText("Travel Package Auto-Generation Service", {
    x: 2.35, y: 2.98, w: 6.0, h: 0.32,
    fontSize: 11, italic: true, color: C.textMute, align: "left",
    fontFace: FONT, margin: 0
  });

  // 하단 3가지 요소 글라스 미니 카드
  const items = [
    { ic: "✈", t: "항공",        s: "Flight",     c: C.blobCyan },
    { ic: "★", t: "호텔",        s: "Hotel",      c: C.blobPink },
    { ic: "◆", t: "현지 액티비티", s: "Activity",   c: C.blobTeal },
  ];
  items.forEach((it, i) => {
    const bx = 0.7 + i * 2.95;
    glassCard(sl, bx, 3.95, 2.75, 1.12, { transparency: 80 });
    // 아이콘 원형
    sl.addShape(pres.shapes.OVAL, {
      x: bx + 0.22, y: 4.2, w: 0.62, h: 0.62,
      fill: { color: it.c, transparency: 30 },
      line: { color: it.c, transparency: 40, width: 1 }
    });
    sl.addText(it.ic, {
      x: bx + 0.22, y: 4.2, w: 0.62, h: 0.62,
      fontSize: 20, bold: true, color: C.textMain,
      align: "center", valign: "middle", margin: 0
    });
    sl.addText(it.t, {
      x: bx + 1.0, y: 4.18, w: 1.65, h: 0.36,
      fontSize: 15, bold: true, color: C.textMain,
      align: "left", valign: "middle", fontFace: FONT_BOLD, margin: 0
    });
    sl.addText(it.s, {
      x: bx + 1.0, y: 4.52, w: 1.65, h: 0.32,
      fontSize: 10, color: C.textMute,
      align: "left", valign: "middle", fontFace: FONT, margin: 0
    });
  });

  // 하단 메타
  sl.addText("v0.1  ·  Service Concept Deck  ·  2026.05", {
    x: 0.7, y: 5.27, w: 8, h: 0.3,
    fontSize: 10, color: C.textMute, align: "left",
    fontFace: FONT, margin: 0
  });
}

// ═══════════════════════════════════════════════
// SLIDE 2 — 문제와 기회
// ═══════════════════════════════════════════════
{
  const sl = pres.addSlide();
  paintBackdrop(sl, "warm");

  // 헤더 칩 + 타이틀
  chip(sl, 0.5, 0.4, 1.0, 0.32, "01", C.blobPink, C.textMain, 11);
  sl.addText("왜 이 서비스가 필요한가?", {
    x: 1.65, y: 0.38, w: 8, h: 0.42,
    fontSize: 22, bold: true, color: C.textMain, align: "left", valign: "middle",
    fontFace: FONT_BOLD, margin: 0
  });
  sl.addText("Pain Points & Opportunity", {
    x: 1.65, y: 0.78, w: 8, h: 0.28,
    fontSize: 11, color: C.textMute, align: "left",
    fontFace: FONT, italic: true, margin: 0
  });

  // ── 좌: 고객 Pain
  glassCard(sl, 0.5, 1.25, 4.5, 2.35);
  sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: 0.7, y: 1.43, w: 0.75, h: 0.28,
    fill: { color: C.blobCyan, transparency: 30 },
    line: { color: C.blobCyan, transparency: 50, width: 0.5 },
    rectRadius: 0.06
  });
  sl.addText("고객", {
    x: 0.7, y: 1.43, w: 0.75, h: 0.28,
    fontSize: 9, bold: true, color: C.textMain,
    align: "center", valign: "middle", margin: 0, fontFace: FONT_BOLD
  });
  sl.addText("Customer Pain Point", {
    x: 1.55, y: 1.42, w: 3.3, h: 0.3,
    fontSize: 12, bold: true, color: C.textMain, align: "left",
    fontFace: FONT_BOLD, margin: 0
  });

  const custPains = [
    "여행 계획 수립에 평균 5~10시간 소요",
    "항공·호텔·액티비티 별도 검색·비교",
    "최적 조합 찾기 어려워 이탈률 높음"
  ];
  custPains.forEach((t, i) => {
    sl.addShape(pres.shapes.OVAL, {
      x: 0.75, y: 1.92 + i * 0.5, w: 0.26, h: 0.26,
      fill: { color: C.blobCyan, transparency: 25 },
      line: { color: C.blobCyan, transparency: 100 }
    });
    sl.addText(`${i + 1}`, {
      x: 0.75, y: 1.92 + i * 0.5, w: 0.26, h: 0.26,
      fontSize: 9, bold: true, color: C.textMain,
      align: "center", valign: "middle", margin: 0, fontFace: FONT_BOLD
    });
    sl.addText(t, {
      x: 1.1, y: 1.88 + i * 0.5, w: 3.7, h: 0.34,
      fontSize: 11, color: C.textSub, align: "left", valign: "middle",
      fontFace: FONT, margin: 0
    });
  });

  // ── 우: 하나투어 Pain
  glassCard(sl, 5.1, 1.25, 4.4, 2.35);
  sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: 5.3, y: 1.43, w: 1.05, h: 0.28,
    fill: { color: C.blobOrange, transparency: 30 },
    line: { color: C.blobOrange, transparency: 50, width: 0.5 },
    rectRadius: 0.06
  });
  sl.addText("하나투어", {
    x: 5.3, y: 1.43, w: 1.05, h: 0.28,
    fontSize: 9, bold: true, color: C.textMain,
    align: "center", valign: "middle", margin: 0, fontFace: FONT_BOLD
  });
  sl.addText("Hanatour Pain Point", {
    x: 6.45, y: 1.42, w: 3.0, h: 0.3,
    fontSize: 12, bold: true, color: C.textMain, align: "left",
    fontFace: FONT_BOLD, margin: 0
  });

  const hanaPains = [
    "수작업 상품 조합 → 인건비 부담",
    "보유 상품 재고 노출 기회 최적화 어려움",
    "상담사 간 맞춤 제안 역량 편차 존재"
  ];
  hanaPains.forEach((t, i) => {
    sl.addShape(pres.shapes.OVAL, {
      x: 5.35, y: 1.92 + i * 0.5, w: 0.26, h: 0.26,
      fill: { color: C.blobOrange, transparency: 25 },
      line: { color: C.blobOrange, transparency: 100 }
    });
    sl.addText(`${i + 1}`, {
      x: 5.35, y: 1.92 + i * 0.5, w: 0.26, h: 0.26,
      fontSize: 9, bold: true, color: C.textMain,
      align: "center", valign: "middle", margin: 0, fontFace: FONT_BOLD
    });
    sl.addText(t, {
      x: 5.7, y: 1.88 + i * 0.5, w: 3.7, h: 0.34,
      fontSize: 11, color: C.textSub, align: "left", valign: "middle",
      fontFace: FONT, margin: 0
    });
  });

  // ── 하단 TO-BE 플로우 글라스 (와이드)
  glassCard(sl, 0.5, 3.85, 9.0, 1.55, { transparency: 80 });
  sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: 0.7, y: 4.0, w: 1.7, h: 0.28,
    fill: { color: C.accent, transparency: 30 },
    line: { color: C.accent, transparency: 50, width: 0.5 },
    rectRadius: 0.06
  });
  sl.addText("TO-BE FLOW", {
    x: 0.7, y: 4.0, w: 1.7, h: 0.28,
    fontSize: 9, bold: true, color: C.textMain,
    align: "center", valign: "middle", margin: 0, fontFace: FONT_BOLD
  });

  const steps = [
    { l: "여행 결심",     s: "Start" },
    { l: "조건 입력",     s: "3 min" },
    { l: "AI 분석",       s: "Auto" },
    { l: "패키지 추천",   s: "Top 3" },
    { l: "비교·선택",     s: "Easy" },
    { l: "원스톱 결제",   s: "Done" }
  ];
  const stepColors = [C.blobCyan, C.blobBlue, C.blobPurple, C.blobPink, C.blobOrange, C.accent];
  steps.forEach((s, i) => {
    const bx = 0.7 + i * 1.45;
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: bx, y: 4.45, w: 1.28, h: 0.78,
      fill: { color: stepColors[i], transparency: 35 },
      line: { color: stepColors[i], transparency: 50, width: 0.6 },
      rectRadius: 0.1
    });
    sl.addText(s.l, {
      x: bx, y: 4.48, w: 1.28, h: 0.42,
      fontSize: 11, bold: true, color: C.textMain,
      align: "center", valign: "middle", margin: 0, fontFace: FONT_BOLD
    });
    sl.addText(s.s, {
      x: bx, y: 4.88, w: 1.28, h: 0.32,
      fontSize: 9, color: "F0F0F0",
      align: "center", valign: "middle", margin: 0, fontFace: FONT
    });
    if (i < steps.length - 1) {
      sl.addText("›", {
        x: bx + 1.27, y: 4.5, w: 0.2, h: 0.7,
        fontSize: 22, bold: true, color: C.textMain,
        align: "center", valign: "middle", margin: 0
      });
    }
  });
}

// ═══════════════════════════════════════════════
// SLIDE 3 — 5가지 핵심 기능
// ═══════════════════════════════════════════════
{
  const sl = pres.addSlide();
  paintBackdrop(sl, "cool");

  chip(sl, 0.5, 0.4, 1.0, 0.32, "02", C.blobPurple, C.textMain, 11);
  sl.addText("5가지 핵심 기능", {
    x: 1.65, y: 0.38, w: 8, h: 0.42,
    fontSize: 22, bold: true, color: C.textMain, align: "left", valign: "middle",
    fontFace: FONT_BOLD, margin: 0
  });
  sl.addText("Five Core Features", {
    x: 1.65, y: 0.78, w: 8, h: 0.28,
    fontSize: 11, color: C.textMute, align: "left",
    fontFace: FONT, italic: true, margin: 0
  });

  const features = [
    { num: "F1", t: "여행 조건 입력",    en: "Input",       c: C.blobCyan,
      body: "자연어 또는 폼 입력\n목적지·기간·인원·예산\n특이사항 (반려동물 등)" },
    { num: "F2", t: "AI 요구사항 분석",  en: "AI Analysis", c: C.blobBlue,
      body: "LLM 기반 조건 자동 파싱\n항공·호텔·액티비티 매핑\n개인화 점수 가중치" },
    { num: "F3", t: "패키지 자동 생성",  en: "Generate",    c: C.blobPurple,
      body: "밸런스/가성비/프리미엄\n3가지 옵션 자동 생성\nDay-by-Day 일정 포함" },
    { num: "F4", t: "비교·커스터마이징", en: "Customize",   c: C.blobPink,
      body: "구성 요소 직접 교체\n총 가격 실시간 재계산\n맞춤 조합 최종 확정" },
    { num: "F5", t: "원스톱 결제·예약",  en: "Checkout",    c: C.accent,
      body: "단일 결제 플로우\n확인서·일정표 자동 발송\n마이페이지 통합 관리" },
  ];

  // 상단 3
  features.slice(0, 3).forEach((f, i) => {
    const bx = 0.5 + i * 3.1;
    glassCard(sl, bx, 1.25, 2.95, 2.0);
    // F넘버 칩
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: bx + 0.22, y: 1.42, w: 0.55, h: 0.36,
      fill: { color: f.c, transparency: 25 },
      line: { color: f.c, transparency: 40, width: 0.6 },
      rectRadius: 0.06
    });
    sl.addText(f.num, {
      x: bx + 0.22, y: 1.42, w: 0.55, h: 0.36,
      fontSize: 11, bold: true, color: C.textMain,
      align: "center", valign: "middle", margin: 0, fontFace: FONT_BOLD
    });
    sl.addText(f.en, {
      x: bx + 0.85, y: 1.42, w: 1.95, h: 0.36,
      fontSize: 9, color: C.textMute, align: "left", valign: "middle",
      fontFace: FONT, italic: true, margin: 0
    });
    sl.addText(f.t, {
      x: bx + 0.22, y: 1.85, w: 2.55, h: 0.36,
      fontSize: 14, bold: true, color: C.textMain, align: "left",
      fontFace: FONT_BOLD, margin: 0
    });
    // 미세 분리선
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: bx + 0.22, y: 2.25, w: 0.5, h: 0.04,
      fill: { color: f.c, transparency: 30 },
      line: { color: f.c, transparency: 100 },
      rectRadius: 0.02
    });
    sl.addText(f.body, {
      x: bx + 0.22, y: 2.36, w: 2.55, h: 0.85,
      fontSize: 10, color: C.textSub, align: "left", valign: "top",
      fontFace: FONT, paraSpaceAfter: 3, margin: 0
    });
  });

  // 하단 2 (중앙 정렬)
  features.slice(3, 5).forEach((f, i) => {
    const bx = 2.05 + i * 3.1;
    glassCard(sl, bx, 3.4, 2.95, 2.0);
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: bx + 0.22, y: 3.57, w: 0.55, h: 0.36,
      fill: { color: f.c, transparency: 25 },
      line: { color: f.c, transparency: 40, width: 0.6 },
      rectRadius: 0.06
    });
    sl.addText(f.num, {
      x: bx + 0.22, y: 3.57, w: 0.55, h: 0.36,
      fontSize: 11, bold: true, color: C.textMain,
      align: "center", valign: "middle", margin: 0, fontFace: FONT_BOLD
    });
    sl.addText(f.en, {
      x: bx + 0.85, y: 3.57, w: 1.95, h: 0.36,
      fontSize: 9, color: C.textMute, align: "left", valign: "middle",
      fontFace: FONT, italic: true, margin: 0
    });
    sl.addText(f.t, {
      x: bx + 0.22, y: 4.0, w: 2.55, h: 0.36,
      fontSize: 14, bold: true, color: C.textMain, align: "left",
      fontFace: FONT_BOLD, margin: 0
    });
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: bx + 0.22, y: 4.4, w: 0.5, h: 0.04,
      fill: { color: f.c, transparency: 30 },
      line: { color: f.c, transparency: 100 },
      rectRadius: 0.02
    });
    sl.addText(f.body, {
      x: bx + 0.22, y: 4.51, w: 2.55, h: 0.85,
      fontSize: 10, color: C.textSub, align: "left", valign: "top",
      fontFace: FONT, paraSpaceAfter: 3, margin: 0
    });
  });
}

// ═══════════════════════════════════════════════
// SLIDE 4 — KPI 목표
// ═══════════════════════════════════════════════
{
  const sl = pres.addSlide();
  paintBackdrop(sl, "data");

  chip(sl, 0.5, 0.4, 1.0, 0.32, "03", C.blobCyan, C.textMain, 11);
  sl.addText("비즈니스 목표 & KPI", {
    x: 1.65, y: 0.38, w: 8, h: 0.42,
    fontSize: 22, bold: true, color: C.textMain, align: "left", valign: "middle",
    fontFace: FONT_BOLD, margin: 0
  });
  sl.addText("Key Performance Indicators", {
    x: 1.65, y: 0.78, w: 8, h: 0.28,
    fontSize: 11, color: C.textMute, align: "left",
    fontFace: FONT, italic: true, margin: 0
  });

  const kpis = [
    { val: "3분",   sub: "패키지 생성 시간",   note: "MVP 기준",         c: C.blobCyan   },
    { val: "25%",  sub: "추천→결제 전환율",  note: "12개월 목표",       c: C.blobPink   },
    { val: "15만", sub: "월간 활성 사용자",   note: "MAU · 12개월",      c: C.blobPurple },
    { val: "80%↑", sub: "자동생성 완료율",     note: "6개월 목표",        c: C.blobBlue   },
    { val: "+20",  sub: "고객 만족도 NPS",    note: "12개월 목표",       c: C.accent2    },
    { val: "75%",  sub: "자체상품 결합판매율", note: "12개월 목표",       c: C.accent     },
  ];

  kpis.forEach((k, i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    const bx = 0.5 + col * 3.1;
    const by = 1.25 + row * 2.1;

    glassCard(sl, bx, by, 2.95, 1.85);
    // 좌측 라이트 컬러 액센트 라인
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: bx + 0.18, y: by + 0.22, w: 0.06, h: 1.4,
      fill: { color: k.c, transparency: 20 },
      line: { color: k.c, transparency: 100 },
      rectRadius: 0.03
    });
    // 큰 수치
    sl.addText(k.val, {
      x: bx + 0.4, y: by + 0.22, w: 2.5, h: 0.78,
      fontSize: 40, bold: true, color: C.textMain,
      align: "left", valign: "middle", margin: 0,
      fontFace: FONT_BOLD
    });
    // 라벨
    sl.addText(k.sub, {
      x: bx + 0.4, y: by + 1.05, w: 2.5, h: 0.32,
      fontSize: 12, bold: true, color: C.textMain,
      align: "left", valign: "middle", margin: 0, fontFace: FONT_BOLD
    });
    // 노트
    sl.addText(k.note, {
      x: bx + 0.4, y: by + 1.38, w: 2.5, h: 0.28,
      fontSize: 9, color: C.textMute,
      align: "left", valign: "middle", margin: 0, fontFace: FONT
    });
  });
}

// ═══════════════════════════════════════════════
// SLIDE 5 — 출시 로드맵
// ═══════════════════════════════════════════════
{
  const sl = pres.addSlide();
  paintBackdrop(sl, "default");

  chip(sl, 0.5, 0.4, 1.0, 0.32, "04", C.accent, C.textMain, 11);
  sl.addText("출시 로드맵", {
    x: 1.65, y: 0.38, w: 8, h: 0.42,
    fontSize: 22, bold: true, color: C.textMain, align: "left", valign: "middle",
    fontFace: FONT_BOLD, margin: 0
  });
  sl.addText("2026 Q2 기획 완료  →  2027 Q1 정식 출시", {
    x: 1.65, y: 0.78, w: 8, h: 0.28,
    fontSize: 11, color: C.textMute, align: "left",
    fontFace: FONT, italic: true, margin: 0
  });

  // 가로 타임라인 (희미한 글로우 라인)
  sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: 0.7, y: 2.05, w: 8.6, h: 0.06,
    fill: { color: C.glass, transparency: 70 },
    line: { color: C.glass, transparency: 100 },
    rectRadius: 0.03
  });

  const phases = [
    { p: "Phase 0", q: "2026 Q2", t: "기획·설계", items: ["요구사항 확정", "UI/UX 설계", "데이터 검토"], c: C.blobCyan   },
    { p: "Phase 1", q: "2026 Q3", t: "MVP 개발",  items: ["핵심 F1~F3", "내부 베타"],                  c: C.blobBlue   },
    { p: "Phase 2", q: "2026 Q4", t: "베타 출시", items: ["제한적 공개", "피드백·개선"],               c: C.blobPurple },
    { p: "Phase 3", q: "2027 Q1", t: "정식 출시", items: ["F4~F5 포함", "마케팅 런칭"],                c: C.blobPink   },
    { p: "Phase 4", q: "2027 Q2~", t: "고도화",   items: ["개인화 고도화", "부가 기능", "B2B 확장"],   c: C.accent     },
  ];

  phases.forEach((p, i) => {
    const bx = 0.5 + i * 1.82;

    // 타임라인 노드 (글로잉 원)
    sl.addShape(pres.shapes.OVAL, {
      x: bx + 0.55, y: 1.72, w: 0.7, h: 0.7,
      fill: { color: p.c, transparency: 50 },
      line: { color: p.c, transparency: 100 }
    });
    sl.addShape(pres.shapes.OVAL, {
      x: bx + 0.66, y: 1.83, w: 0.48, h: 0.48,
      fill: { color: p.c, transparency: 15 },
      line: { color: C.glass, transparency: 60, width: 0.8 }
    });
    sl.addText(`${i + 1}`, {
      x: bx + 0.66, y: 1.83, w: 0.48, h: 0.48,
      fontSize: 12, bold: true, color: C.textMain,
      align: "center", valign: "middle", margin: 0, fontFace: FONT_BOLD
    });

    // 글라스 카드
    glassCard(sl, bx + 0.05, 2.6, 1.7, 2.55);

    // Phase
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: bx + 0.18, y: 2.72, w: 1.0, h: 0.28,
      fill: { color: p.c, transparency: 30 },
      line: { color: p.c, transparency: 50, width: 0.5 },
      rectRadius: 0.06
    });
    sl.addText(p.p, {
      x: bx + 0.18, y: 2.72, w: 1.0, h: 0.28,
      fontSize: 9, bold: true, color: C.textMain,
      align: "center", valign: "middle", margin: 0, fontFace: FONT_BOLD
    });
    // 분기
    sl.addText(p.q, {
      x: bx + 0.18, y: 3.05, w: 1.4, h: 0.28,
      fontSize: 10, color: C.textSub, align: "left",
      fontFace: FONT, margin: 0
    });
    // 제목
    sl.addText(p.t, {
      x: bx + 0.18, y: 3.35, w: 1.45, h: 0.4,
      fontSize: 14, bold: true, color: C.textMain, align: "left",
      fontFace: FONT_BOLD, margin: 0
    });
    // 미세 라인
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: bx + 0.18, y: 3.78, w: 0.4, h: 0.04,
      fill: { color: p.c, transparency: 30 },
      line: { color: p.c, transparency: 100 },
      rectRadius: 0.02
    });
    // 아이템
    p.items.forEach((it, j) => {
      sl.addText("·  " + it, {
        x: bx + 0.18, y: 3.92 + j * 0.36, w: 1.45, h: 0.32,
        fontSize: 10, color: C.textSub, align: "left",
        fontFace: FONT, margin: 0
      });
    });
  });

  // 하단 푸터 글라스
  sl.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.32, w: 10, h: 0.31,
    fill: { color: "000000", transparency: 50 },
    line: { color: "000000", transparency: 100 }
  });
  sl.addText("본 문서는 초안이며 이해관계자 검토 후 지속 업데이트됩니다.   |   하나투어 AI 트립 플래너 v0.1", {
    x: 0.5, y: 5.32, w: 9, h: 0.31,
    fontSize: 9, color: C.textMute, align: "center", valign: "middle",
    fontFace: FONT, margin: 0
  });
}

// ─── 저장 ───
pres.writeFile({ fileName: "하나투어_AI트립플래너_기획서.pptx" })
  .then(() => console.log("✅ 저장 완료 (Glassmorphism Edition)"))
  .catch(e => { console.error("❌ 오류:", e); process.exit(1); });
