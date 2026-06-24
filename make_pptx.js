const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title  = "MFC 입지 최적화 에이전트";
pres.author = "MCP Agent";

// ── Palette ──────────────────────────────────────────────────
const C = {
  navy:    "1E2761",
  blue:    "2563EB",
  purple:  "7C3AED",
  green:   "059669",
  teal:    "0891B2",
  orange:  "EA580C",
  red:     "DC2626",
  pink:    "DB2777",
  white:   "FFFFFF",
  offWhite:"F8FAFC",
  light:   "EFF6FF",
  dark:    "111827",
  mid:     "374151",
  muted:   "6B7280",
  border:  "E5E7EB",
};

// ── Helpers ──────────────────────────────────────────────────
function makeShadow() {
  return { type: "outer", color: "000000", blur: 8, offset: 3, angle: 135, opacity: 0.10 };
}

function accentBar(slide, color) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.09,
    fill: { color },
    line: { color, width: 0 },
  });
}

function tag(slide, text, color) {
  slide.addText(text, {
    x: 0.55, y: 0.18, w: 4, h: 0.22,
    fontSize: 9, bold: true, color,
    charSpacing: 2, margin: 0,
  });
}

function slideTitle(slide, text) {
  slide.addText(text, {
    x: 0.55, y: 0.42, w: 8.9, h: 0.72,
    fontSize: 24, bold: true, color: C.dark,
    margin: 0,
  });
}

function slideNum(slide, n, total) {
  slide.addText(`${n} / ${total}`, {
    x: 8.8, y: 5.35, w: 1.1, h: 0.2,
    fontSize: 9, color: C.muted, align: "right", margin: 0,
  });
}

function card(slide, x, y, w, h, opts = {}) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w, h,
    fill: { color: opts.fill || C.offWhite },
    line: { color: opts.line || C.border, width: 0.75 },
    shadow: makeShadow(),
  });
}

function leftBorder(slide, x, y, h, color) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w: 0.06, h,
    fill: { color },
    line: { color, width: 0 },
  });
}

const TOTAL = 7;

// ════════════════════════════════════════════════════════════
// SLIDE 1 — Title
// ════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: C.navy };

  // Top gradient bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.12,
    fill: { color: C.blue }, line: { color: C.blue, width: 0 },
  });

  // Tag
  s.addText("AI AGENT PROJECT", {
    x: 0.7, y: 1.5, w: 5, h: 0.28,
    fontSize: 10, bold: true, color: "93C5FD",
    charSpacing: 3, margin: 0,
  });

  // Main title
  s.addText("MFC 입지 최적화 에이전트", {
    x: 0.7, y: 1.9, w: 8.6, h: 1.1,
    fontSize: 36, bold: true, color: C.white, margin: 0,
  });

  // Sub
  s.addText("LLM-based ReAct Agent for Micro Fulfillment Center Site Analysis", {
    x: 0.7, y: 3.05, w: 8.6, h: 0.35,
    fontSize: 13, color: "CBD5E1", margin: 0,
  });

  // Chips
  const chips = ["Gemini 2.5 Flash", "ReAct Pattern", "SQLite · Kakao API", "서울시 건축물대장"];
  chips.forEach((txt, i) => {
    const cx = 0.7 + i * 2.35;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: cx, y: 3.65, w: 2.15, h: 0.36,
      fill: { color: "1E3A5F" }, line: { color: "3B82F6", width: 0.75 },
      rectRadius: 0.1,
    });
    s.addText(txt, {
      x: cx, y: 3.65, w: 2.15, h: 0.36,
      fontSize: 10, color: "93C5FD", align: "center", valign: "middle", margin: 0,
    });
  });

  slideNum(s, 1, TOTAL);
}

// ════════════════════════════════════════════════════════════
// SLIDE 2 — Problem & Solution
// ════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  accentBar(s, C.green);
  tag(s, "PROBLEM & SOLUTION", C.green);
  slideTitle(s, "왜 이 에이전트가 필요한가?");

  const panels = [
    { x: 0.4,  y: 1.3, color: "EF4444", label: "기존 방식의 한계",
      body: "유동인구 · 임대료 · 건물 용도 · 직장인 구성비를\n전문가가 수작업으로 수집 → 수 시간 소요" },
    { x: 5.2,  y: 1.3, color: "22C55E", label: "에이전트의 해결",
      body: "이종 데이터 자동 통합 + AI 추론으로\n수 분 내 TOP 3 입지 추천 생성" },
    { x: 0.4,  y: 3.1, color: "EF4444", label: "조건 변경의 어려움",
      body: '"임대료 기준을 낮춰줘" 같은 조건 수정마다\n데이터 재수집 필요' },
    { x: 5.2,  y: 3.1, color: "22C55E", label: "동적 기준 수정",
      body: "자연어 조건을 파싱해 DB 필터 규칙을\n실시간으로 수정 · 재분석" },
  ];

  panels.forEach(p => {
    card(s, p.x, p.y, 4.6, 1.65);
    leftBorder(s, p.x, p.y, 1.65, p.color);
    s.addText(p.label.toUpperCase(), {
      x: p.x + 0.18, y: p.y + 0.14, w: 4.2, h: 0.22,
      fontSize: 9, bold: true, color: p.color, charSpacing: 1, margin: 0,
    });
    s.addText(p.body, {
      x: p.x + 0.18, y: p.y + 0.42, w: 4.2, h: 1.1,
      fontSize: 12, color: C.mid, margin: 0,
    });
  });

  slideNum(s, 2, TOTAL);
}

// ════════════════════════════════════════════════════════════
// SLIDE 3 — Architecture
// ════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  accentBar(s, C.purple);
  tag(s, "SYSTEM ARCHITECTURE", C.purple);
  slideTitle(s, "시스템 3-레이어 구조");

  const layers = [
    { label: "ENTRY",       color: C.blue,   bg: "EFF6FF", items: ["사용자 자연어 질의", "CLI / chat_loop"] },
    { label: "AGENT LOOP",  color: C.purple,  bg: "F5F3FF", items: ["Gemini 2.5 Flash", "ReAct (최대 15 스텝)", "System Prompt 기반 제어", "자기 수정 전략"] },
    { label: "TOOL LAYER",  color: C.green,   bg: "F0FDF4", items: ["load_filter_rules", "adjust_filter_rules", "search_buildings", "collect_and_filter", "search_web", "expand_search_area"] },
    { label: "DATA LAYER",  color: C.orange,  bg: "FFF7ED", items: ["건축물대장 CSV", "생활인구 CSV", "임대료 CSV", "Kakao Local API", "SQLite DB"] },
    { label: "OUTPUT",      color: C.pink,    bg: "FDF2F8", items: ["Gemini TOP 3 추천 + 이유", "results/*.txt 저장"] },
  ];

  const rowH = 0.68;
  const startY = 1.25;

  layers.forEach((layer, i) => {
    const y = startY + i * (rowH + 0.06);
    // Row bg
    s.addShape(pres.shapes.RECTANGLE, {
      x: 0.3, y, w: 9.4, h: rowH,
      fill: { color: layer.bg }, line: { color: layer.color, width: 0.5 },
    });
    // Label
    s.addText(layer.label, {
      x: 0.38, y: y + 0.05, w: 1.15, h: rowH - 0.1,
      fontSize: 9, bold: true, color: layer.color, valign: "middle", margin: 0,
    });
    // Chips
    layer.items.forEach((item, j) => {
      const cx = 1.6 + j * 1.33;
      if (cx + 1.2 > 9.8) return;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: cx, y: y + 0.14, w: 1.25, h: 0.38,
        fill: { color: C.white }, line: { color: layer.color, width: 0.5 },
        rectRadius: 0.07,
      });
      s.addText(item, {
        x: cx, y: y + 0.14, w: 1.25, h: 0.38,
        fontSize: 8.5, color: layer.color, align: "center", valign: "middle", margin: 0,
      });
    });
  });

  slideNum(s, 3, TOTAL);
}

// ════════════════════════════════════════════════════════════
// SLIDE 4 — Data Flow
// ════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  accentBar(s, C.teal);
  tag(s, "DATA FLOW", C.teal);
  slideTitle(s, "한 번의 분석 — 툴 호출 흐름");

  const steps = [
    { n: "1", color: C.blue,   title: "load_filter_rules",
      desc: "DB에서 MFC 평가 기준(Hard · Soft Filter 룰) 로드 — 반드시 첫 번째" },
    { n: "2", color: C.purple,  title: "adjust_filter_rules",
      desc: "조건 명시 시에만: 수치 조건을 DB 룰에 반영 (연면적 · 임대료 등)" },
    { n: "3", color: C.green,   title: "search_buildings",
      desc: "건축물대장 CSV → 연면적 · 층수 · 용도 필터링 → 최대 20개 후보 발굴" },
    { n: "4", color: "BE185D",  title: "collect_and_filter",
      desc: "좌표 변환 → 생활인구 · 임대료 결합 → Hard Filter → Soft Filter 점수화" },
    { n: "5", color: C.orange,  title: "rank_candidates",
      desc: "TOP 10을 Gemini에 재전달 → TOP 3 + 자연어 추천 이유 생성" },
  ];

  steps.forEach((st, i) => {
    const y = 1.3 + i * 0.82;
    // Number circle
    s.addShape(pres.shapes.OVAL, {
      x: 0.35, y: y + 0.04, w: 0.38, h: 0.38,
      fill: { color: st.color }, line: { color: st.color, width: 0 },
    });
    s.addText(st.n, {
      x: 0.35, y: y + 0.04, w: 0.38, h: 0.38,
      fontSize: 12, bold: true, color: C.white, align: "center", valign: "middle", margin: 0,
    });
    // Title
    s.addText(st.title, {
      x: 0.88, y, w: 4.5, h: 0.3,
      fontSize: 12, bold: true, color: C.dark, margin: 0,
    });
    // Desc
    s.addText(st.desc, {
      x: 0.88, y: y + 0.3, w: 8.8, h: 0.38,
      fontSize: 10.5, color: C.muted, margin: 0,
    });
    // Connector arrow
    if (i < steps.length - 1) {
      s.addShape(pres.shapes.LINE, {
        x: 0.54, y: y + 0.44, w: 0, h: 0.36,
        line: { color: C.border, width: 1.5 },
      });
    }
  });

  s.addText("* passed_count < 3 시: ① Soft threshold 완화 → ② 인접 구 확장 → ③ 한계 명시 (자기 수정)", {
    x: 0.35, y: 5.28, w: 9.3, h: 0.22,
    fontSize: 9, color: C.muted, italic: true, margin: 0,
  });

  slideNum(s, 4, TOTAL);
}

// ════════════════════════════════════════════════════════════
// SLIDE 5 — Filter Logic
// ════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  accentBar(s, C.red);
  tag(s, "FILTERING LOGIC", C.red);
  slideTitle(s, "Hard Filter · Soft Filter 상세");

  // ── Hard Filter card ──────────────────────────────
  card(s, 0.35, 1.3, 4.4, 3.9);
  s.addText("Hard Filter — 즉시 탈락", {
    x: 0.5, y: 1.44, w: 4.1, h: 0.3,
    fontSize: 12, bold: true, color: C.red, margin: 0,
  });
  s.addShape(pres.shapes.LINE, {
    x: 0.5, y: 1.82, w: 4.1, h: 0,
    line: { color: "FCA5A5", width: 1 },
  });

  const hardRows = [
    ["건물 주용도", "주거 전용 제외"],
    ["단독주택 · 공동주택", "즉시 탈락"],
    ["허용 용도", "근린생활 · 업무 · 창고"],
    ["DB 룰 기반", "filter_type = 'hard'"],
  ];
  hardRows.forEach(([field, val], i) => {
    const y = 1.97 + i * 0.68;
    s.addText(field, { x: 0.55, y, w: 2.3, h: 0.32, fontSize: 11, color: C.mid, margin: 0 });
    s.addText(val,   { x: 2.85, y, w: 1.75, h: 0.32, fontSize: 11, bold: true, color: C.red, align: "right", margin: 0 });
    if (i < hardRows.length - 1) {
      s.addShape(pres.shapes.LINE, { x: 0.5, y: y + 0.38, w: 4.1, h: 0, line: { color: C.border, width: 0.5 } });
    }
  });

  // ── Soft Filter card ──────────────────────────────
  card(s, 5.25, 1.3, 4.4, 3.9);
  s.addText("Soft Filter — 가중 점수화 (만점 100점)", {
    x: 5.4, y: 1.44, w: 4.0, h: 0.3,
    fontSize: 12, bold: true, color: C.purple, margin: 0,
  });
  s.addShape(pres.shapes.LINE, {
    x: 5.4, y: 1.82, w: 4.0, h: 0,
    line: { color: "C4B5FD", width: 1 },
  });

  const softRows = [
    { field: "유동인구  (기준 3,000명)", wt: 50, bar: 2.5 },
    { field: "직장인 비율  (기준 35%)",   wt: 35, bar: 1.75 },
    { field: "노인 비율  (기준 25% 이하)", wt: 15, bar: 0.75 },
  ];
  softRows.forEach((row, i) => {
    const y = 1.97 + i * 0.88;
    s.addText(row.field, { x: 5.4, y, w: 4.0, h: 0.28, fontSize: 11, color: C.mid, margin: 0 });
    // Bar bg
    s.addShape(pres.shapes.RECTANGLE, {
      x: 5.4, y: y + 0.32, w: 3.2, h: 0.22,
      fill: { color: "EDE9FE" }, line: { color: "EDE9FE", width: 0 },
    });
    // Bar fill
    s.addShape(pres.shapes.RECTANGLE, {
      x: 5.4, y: y + 0.32, w: row.bar, h: 0.22,
      fill: { color: C.purple }, line: { color: C.purple, width: 0 },
    });
    // Weight label
    s.addText(`${row.wt}%`, {
      x: 8.65, y: y + 0.28, w: 0.75, h: 0.28,
      fontSize: 11, bold: true, color: C.purple, align: "right", margin: 0,
    });
  });

  s.addText("threshold 이탈 시 → 추가 제외 처리", {
    x: 5.4, y: 4.65, w: 4.0, h: 0.28,
    fontSize: 10, color: C.muted, italic: true, margin: 0,
  });

  slideNum(s, 5, TOTAL);
}

// ════════════════════════════════════════════════════════════
// SLIDE 6 — Design Highlights
// ════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: C.white };
  accentBar(s, C.orange);
  tag(s, "DESIGN HIGHLIGHTS", C.orange);
  slideTitle(s, "핵심 설계 포인트 3가지");

  const cards = [
    { num: "01", color: C.blue,   title: "런타임 규칙 수정",
      body: "평가 기준이 DB에 분리 저장.\n자연어 조건을 파싱해 기준값을\n실시간 수정하고 스냅샷으로\n이력 보존.\n코드 수정 없이 조건 전환 가능." },
    { num: "02", color: C.purple,  title: "계층적 자기 수정",
      body: "passed_count < 3 시:\n① Soft threshold 완화\n② 인접 구 자동 확장\n③ 한계 명시\n사람 개입 없이 3단계 대응." },
    { num: "03", color: C.green,   title: "이중 Gemini 구조",
      body: "ReAct 루프 (temp 0.2)\n→ 정밀한 툴 호출\n\nRanker 호출\n→ 자연어 추천 이유 생성\n역할별 최적화." },
  ];

  cards.forEach((c, i) => {
    const x = 0.35 + i * 3.2;
    // Card bg
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.3, w: 3.0, h: 3.9,
      fill: { color: C.offWhite }, line: { color: C.border, width: 0.75 },
      shadow: makeShadow(),
    });
    // Top color bar
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.3, w: 3.0, h: 0.12,
      fill: { color: c.color }, line: { color: c.color, width: 0 },
    });
    // Number
    s.addText(c.num, {
      x: x + 0.18, y: 1.5, w: 1.2, h: 0.6,
      fontSize: 28, bold: true, color: c.color, margin: 0,
    });
    // Title
    s.addText(c.title, {
      x: x + 0.18, y: 2.12, w: 2.6, h: 0.38,
      fontSize: 13, bold: true, color: C.dark, margin: 0,
    });
    // Body
    s.addText(c.body, {
      x: x + 0.18, y: 2.56, w: 2.65, h: 2.5,
      fontSize: 10.5, color: C.mid, margin: 0,
    });
  });

  slideNum(s, 6, TOTAL);
}

// ════════════════════════════════════════════════════════════
// SLIDE 7 — Closing
// ════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: C.navy };

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.12,
    fill: { color: C.blue }, line: { color: C.blue, width: 0 },
  });

  s.addText("CONCLUSION", {
    x: 0.5, y: 1.3, w: 9, h: 0.28,
    fontSize: 10, bold: true, color: "93C5FD",
    charSpacing: 3, align: "center", margin: 0,
  });

  s.addText("전문가 수작업 분석을\n수 분 내 자동화", {
    x: 0.5, y: 1.7, w: 9, h: 1.4,
    fontSize: 32, bold: true, color: C.white, align: "center", margin: 0,
  });

  s.addText("필터 규칙만 교체하면 다양한 업종으로 확장 가능한 범용 구조\n건물 내부 설비(냉장·전기 용량 등)는 현장 확인이 필요합니다", {
    x: 1.0, y: 3.25, w: 8, h: 0.72,
    fontSize: 13, color: "CBD5E1", align: "center", margin: 0,
  });

  const chips = ["Gemini 2.5 Flash", "ReAct Pattern", "Dynamic Filter Rules", "서울시 건축물대장", "Kakao Local API", "SQLite"];
  const chipColors  = [C.blue, C.purple, C.green, "475569", "475569", "475569"];
  const chipBg      = ["1E3A5F", "2E1A5F", "1A3D2B", "2D3748", "2D3748", "2D3748"];

  chips.forEach((txt, i) => {
    const col = i < 3 ? i : i - 3;
    const row = i < 3 ? 0 : 1;
    const cx  = 1.5 + col * 2.5;
    const cy  = 4.18 + row * 0.56;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: cx, y: cy, w: 2.2, h: 0.36,
      fill: { color: chipBg[i] }, line: { color: chipColors[i], width: 0.75 },
      rectRadius: 0.1,
    });
    s.addText(txt, {
      x: cx, y: cy, w: 2.2, h: 0.36,
      fontSize: 10, color: i < 3 ? "93C5FD" : "94A3B8",
      align: "center", valign: "middle", margin: 0,
    });
  });

  slideNum(s, 7, TOTAL);
}

// ── Write file ──────────────────────────────────────────────
pres.writeFile({ fileName: "MFC_에이전트_발표.pptx" })
  .then(() => console.log("DONE: MFC_에이전트_발표.pptx"))
  .catch(e => { console.error(e); process.exit(1); });
