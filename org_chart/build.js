const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const { FaCompass, FaBolt, FaLink, FaUser, FaChartLine, FaUserTie, FaBuilding, FaLayerGroup, FaHandshake, FaArrowTrendUp } = require("react-icons/fa6");
const { applyTheme } = require(
  "/root/.claude/skills/synced/2c5b7daf-3202-4875-84da-f6e21fc26b84_907ed1dd-2962-4f55-bacc-cab847240f90/pptx/scripts/apply_theme.js"
);

const OUT = process.argv[2] || "team_org.pptx";

// ── Palette ─────────────────────────────────────────────
// Advisory = deep slate (무게·신뢰), Execution = vermilion (속도·현장), Bridge = ink
const HEX = {
  ink: "161B26",
  adv: "2E3D5C",
  exe: "E0522B",
  advTint: "E7EBF2",
  exeTint: "FBE7E0",
  mute: "6B7280",
  line: "D5D9E0",
  white: "FFFFFF",
  bg2: "F4F5F8",
};
const THEME = {
  name: "Advisory x Execution",
  headFontFace: "Malgun Gothic",
  bodyFontFace: "Malgun Gothic",
  colors: {
    dk1: HEX.ink, lt1: HEX.white, dk2: HEX.adv, lt2: HEX.bg2,
    accent1: HEX.exe, accent2: HEX.adv, accent3: HEX.advTint, accent4: HEX.exeTint,
    accent5: HEX.mute, accent6: HEX.line, hlink: HEX.adv, folHlink: HEX.mute,
  },
};

async function icon(Comp, hex, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Comp, { color: "#" + hex, size: String(size) }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "조직도 및 팀 소개";
  const C = pres.SchemeColor;
  const ADV = C.text2, EXE = C.accent1, INK = C.text1, WHITE = C.background1;
  const ADV_T = C.accent3, EXE_T = C.accent4, MUTE = C.accent5, LINE = C.accent6, BG2 = C.background2;

  const IC = {
    advW: await icon(FaCompass, HEX.white),
    exeW: await icon(FaBolt, HEX.white),
    linkW: await icon(FaLink, HEX.white),
    user: await icon(FaUser, "A7AEBB"),
    userW: await icon(FaUser, "8C95A8"),
    loopW: await icon(FaChartLine, HEX.white),
    tieW: await icon(FaUserTie, HEX.white),
    bldgW: await icon(FaBuilding, HEX.white),
    layerW: await icon(FaLayerGroup, HEX.white),
    handW: await icon(FaHandshake, HEX.white),
    trendW: await icon(FaArrowTrendUp, HEX.white),
  };

  // ── Layout: title only ───────────────────────────────
  pres.defineSlideMaster({
    title: "TITLE_ONLY",
    background: { color: WHITE },
    objects: [
      { placeholder: { options: { name: "eyebrow", type: "body", x: 0.6, y: 0.45, w: 8, h: 0.35,
          fontSize: 12, bold: true, color: EXE, charSpacing: 3, margin: 0, valign: "middle" }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.8, w: 12.1, h: 0.75,
          fontSize: 30, bold: true, color: INK, margin: 0, valign: "middle", align: "left" }, text: "" } },
    ],
    slideNumber: { x: 12.3, y: 6.95, w: 0.5, h: 0.3, fontSize: 10, color: MUTE, align: "right" },
  });

  pres.defineSlideMaster({
    title: "PLAIN",
    background: { color: WHITE },
    objects: [],
    slideNumber: { x: 12.3, y: 6.95, w: 0.5, h: 0.3, fontSize: 10, color: MUTE, align: "right" },
  });

  const header = (s, eyebrow, title) => {
    s.addText(eyebrow, { placeholder: "eyebrow" });
    s.addText(title, { placeholder: "title" });
  };
  const tx = (s, text, o) => s.addText(text, { isTextBox: true, margin: 0, ...o });

  // Small person card (white, shadow) – used on slide 1
  const personCard = (s, x, y, w, h, name, accent, id) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: WHITE },
      line: { color: LINE, width: 0.75 }, objectName: `card-${id}`,
      shadow: { type: "outer", color: "000000", opacity: 0.08, blur: 6, offset: 2, angle: 90 } });
    s.addShape(pres.shapes.OVAL, { x: x + 0.22, y: y + (h - 0.7) / 2, w: 0.7, h: 0.7, fill: { color: BG2 },
      line: { color: LINE, width: 0.75 }, objectName: `photo-${id}` });
    s.addImage({ data: IC.user, x: x + 0.39, y: y + (h - 0.7) / 2 + 0.17, w: 0.36, h: 0.36, altText: "사진 자리" });
    tx(s, name, { x: x + 1.08, y: y + 0.2, w: w - 1.2, h: 0.42, fontSize: 18, bold: true, color: INK, valign: "middle" });
    tx(s, "[직함 / 소속]", { x: x + 1.08, y: y + 0.62, w: w - 1.2, h: 0.32, fontSize: 11, color: MUTE, valign: "top" });
  };

  // ════════════════════════════════════════════════════
  // Mars Korea 이해 — 공통 데이터
  // ════════════════════════════════════════════════════
  const MK = {
    timeline: [
      ["1992.03", "한국마즈(유) 설립"],
      ["2019", "GPTW 대한민국 일하기 좋은 100대 기업 10년 연속"],
      ["2020", "GPTW 아시아 일하기 좋은 기업 3년 연속"],
      ["2024.06", "이두호 대표이사 선임"],
      ["2025.12", "Mars, Kellanova 인수 완료"],
      ["2026.09", "켈로그 · 프링글스 통합 운영, 첫 통합 타운홀"],
    ],
    portfolio: [
      { c: "초콜릿", b: "스니커즈 · M&M'S · 트윅스 · 도브 · 몰티져스" },
      { c: "껌 · 민트 · 캔디", b: "이클립스 · 스키틀즈" },
      { c: "시리얼", b: "켈로그", n: true },
      { c: "견과류 바", b: "BE-KIND" },
      { c: "짭짤한 스낵", b: "프링글스", n: true },
      { c: "펫케어", b: "시저 · 위스카스 · 그리니즈", out: true },
    ],
    principles: [
      ["Q", "Quality", "품질", "디테일까지 타협 없는 결과물"],
      ["R", "Responsibility", "책임", "지시를 기다리지 않는 주인의식"],
      ["M", "Mutuality", "상호이익", "모든 이해관계자와 함께 이익"],
      ["E", "Efficiency", "효율", "적은 자원으로 더 큰 가치"],
      ["F", "Freedom", "자유", "책임이 따르는 자유"],
    ],
    source: "출처: 한국마즈 · Mars, Incorporated 공식 발표, 언론 보도(2024.06~2026.09) 종합",
  };
  const mkHeader = (s, title, sub) => {
    tx(s, "Mars Korea 이해", { x: 0.6, y: 0.5, w: 4, h: 0.3, fontSize: 12, bold: true, color: EXE });
    tx(s, title, { x: 0.6, y: 0.82, w: 12.1, h: 0.6, fontSize: 26, bold: true, color: INK });
    if (sub) tx(s, sub, { x: 0.6, y: 1.42, w: 12.1, h: 0.35, fontSize: 14, color: MUTE });
  };

  // ════════════════════════════════════════════════════
  // Mars Korea A안 — 팩트시트형 (숫자 4 + 연혁 · 포트폴리오 · 리더십/원칙)
  // ════════════════════════════════════════════════════
  pres.addSection({ title: "Mars Korea 이해" });
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "Mars Korea 이해" });
    mkHeader(s, "스낵 · 시리얼 · 펫케어를 아우르는 한국마즈의 새로운 단계",
      "1992년 설립 이후 34년, Mars의 Kellanova 인수로 국내 사업 포트폴리오가 확장되었습니다");

    // Stats
    const stats = [
      [[["1992", 28]], "한국마즈(유) 설립 · 03.01"],
      [[["2,004.7", 28], ["억 원", 14]], "2025 매출액"],
      [[["232.0", 28], ["억 원", 14]], "2025 영업이익 · 영업이익률 약 11.6%"],
      [[["650", 28], ["억 달러+", 14]], "Mars 글로벌 매출 · Kellanova 합산\n2025 기준 · 어소시에이트 17만 명+"],
    ];
    const sg = 0.25, sw = (12.13 - sg * 3) / 4, sy = 1.98;
    stats.forEach(([num, lab], i) => {
      const x = 0.6 + i * (sw + sg);
      s.addShape(pres.shapes.LINE, { x, y: sy, w: sw, h: 0, line: { color: INK, width: 1.25 } });
      tx(s, num.map(([t, f]) => ({ text: t, options: { fontSize: f, bold: true, color: i === 3 ? ADV : INK } })),
        { x, y: sy + 0.1, w: sw, h: 0.55, valign: "bottom" });
      tx(s, lab, { x, y: sy + 0.7, w: sw, h: 0.45, fontSize: 11, color: MUTE, valign: "top", lineSpacingMultiple: 1.05 });
    });

    const ry = 3.45;
    const colHead = (x, w, t) => {
      tx(s, t, { x, y: ry, w, h: 0.32, fontSize: 13, bold: true, color: INK, valign: "middle" });
      s.addShape(pres.shapes.LINE, { x, y: ry + 0.38, w, h: 0, line: { color: INK, width: 1.25 } });
    };

    // Col 1: timeline
    const c1 = 0.6, w1 = 3.95;
    colHead(c1, w1, "연혁");
    s.addShape(pres.shapes.LINE, { x: c1 + 0.06, y: ry + 0.62, w: 0, h: 2.45, line: { color: LINE, width: 1 } });
    MK.timeline.forEach(([yr, t], i) => {
      const y = ry + 0.5 + i * 0.49, last = i === MK.timeline.length - 1;
      s.addShape(pres.shapes.OVAL, { x: c1, y: y + 0.12, w: 0.12, h: 0.12, fill: { color: last ? EXE : INK }, line: { type: "none" } });
      tx(s, yr, { x: c1 + 0.25, y, w: 0.8, h: 0.36, fontSize: 11, bold: true, color: last ? EXE : INK, valign: "top" });
      tx(s, t, { x: c1 + 1.05, y, w: w1 - 1.05, h: 0.46, fontSize: 11, color: last ? INK : MUTE, bold: last, valign: "top", lineSpacingMultiple: 1.0 });
    });

    // Col 2: portfolio
    const c2 = 4.9, w2 = 4.05;
    colHead(c2, w2, "브랜드 포트폴리오");
    let py = ry + 0.5;
    MK.portfolio.forEach((p) => {
      const h = p.b.length > 18 ? 0.62 : 0.44;
      tx(s, p.c, { x: c2, y: py, w: 1.2, h: 0.36, fontSize: 11, bold: true, color: p.out ? "A7AEBB" : MUTE, valign: "top" });
      tx(s, p.b, { x: c2 + 1.25, y: py, w: w2 - 1.25 - (p.n || p.out ? 0.85 : 0), h, fontSize: 12, bold: true,
        color: p.out ? "A7AEBB" : INK, valign: "top", lineSpacingMultiple: 1.05 });
      if (p.n) {
        s.addShape(pres.shapes.RECTANGLE, { x: c2 + w2 - 0.6, y: py + 0.02, w: 0.6, h: 0.26, fill: { color: EXE }, line: { type: "none" } });
        tx(s, "NEW", { x: c2 + w2 - 0.6, y: py + 0.02, w: 0.6, h: 0.26, fontSize: 10, bold: true, color: WHITE, align: "center", valign: "middle" });
      }
      if (p.out) tx(s, "RFP 범위 외", { x: c2 + w2 - 0.85, y: py, w: 0.85, h: 0.3, fontSize: 10, color: "A7AEBB", align: "right" });
      py += h;
    });

    // Col 3: leader + principles
    const c3 = 9.3, w3 = 12.73 - c3;
    s.addShape(pres.shapes.RECTANGLE, { x: c3, y: ry, w: w3, h: 1.85, fill: { color: INK }, line: { type: "none" }, objectName: "leader" });
    tx(s, [
      { text: "이두호 대표이사", options: { fontSize: 14, bold: true, color: WHITE, breakLine: true } },
      { text: "2024.06 선임 · 통합 사업 총괄", options: { fontSize: 10, color: "FFB49E", breakLine: true } },
      { text: "바이어스도르프 · 유니레버 · 다이슨 코리아,\n페르페티 반 멜 동북아 총괄(2021~)", options: { fontSize: 10, color: "C9CFDB", breakLine: true } },
      { text: "“한국에서 마즈가 새로운 단계로 나아가는 중요한 이정표”", options: { fontSize: 11, bold: true, color: WHITE } },
    ], { x: c3 + 0.25, y: ry + 0.15, w: w3 - 0.45, h: 1.6, valign: "top", paraSpaceAfter: 5 });

    const py3 = ry + 2.05;
    tx(s, "The Five Principles", { x: c3, y: py3, w: w3, h: 0.3, fontSize: 12, bold: true, color: INK });
    const bw = (w3 - 0.08 * 4) / 5;
    MK.principles.forEach(([L, en, ko], i) => {
      const x = c3 + i * (bw + 0.08), mut = L === "M";
      s.addShape(pres.shapes.RECTANGLE, { x, y: py3 + 0.38, w: bw, h: bw, fill: { color: mut ? EXE : INK }, line: { type: "none" } });
      tx(s, L, { x, y: py3 + 0.38, w: bw, h: bw, fontSize: 20, bold: true, color: WHITE, align: "center", valign: "middle" });
      tx(s, ko, { x: x - 0.05, y: py3 + 0.42 + bw, w: bw + 0.1, h: 0.28, fontSize: 10, bold: mut, color: mut ? EXE : INK, align: "center" });
    });

    tx(s, MK.source, { x: 0.6, y: 6.97, w: 10, h: 0.26, fontSize: 10, color: MUTE, valign: "middle" });
    s.addNotes("Mars Korea 이해 A안(팩트시트형). 상단 숫자 4개, 하단 연혁 · 포트폴리오 · 리더십과 5대 원칙. 펫케어는 이번 RFP 범위 밖이라 회색으로 표시했습니다. Mars 글로벌 수치는 2025년 Kellanova 합산 기준(Mars 발표)입니다. 영업이익률 11.6%는 232.03억 ÷ 2,004.7억으로 계산한 값입니다.");
  }

  // ════════════════════════════════════════════════════
  // Mars Korea B안 — 스토리형 (가로 연혁 + 무엇을 · 누가 ·어떻게)
  // ════════════════════════════════════════════════════
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "Mars Korea 이해" });
    tx(s, "Mars Korea 이해", { x: 0.6, y: 0.5, w: 4, h: 0.3, fontSize: 12, bold: true, color: EXE });
    tx(s, "통합 원년을 맞은 한국마즈,\n새로운 단계의 출발점에 서다", { x: 0.6, y: 0.82, w: 6.7, h: 1.15, fontSize: 26, bold: true, color: INK,
      valign: "top", lineSpacingMultiple: 1.05 });

    // stats right
    const st = [["1992", "", "설립"], ["2,004.7", "억 원", "2025 매출액"], ["232.0", "억 원", "2025 영업이익"]];
    const sx0 = 7.45, sw = (12.73 - sx0) / 3;
    st.forEach(([n, u, l], i) => {
      const x = sx0 + i * sw;
      if (i > 0) s.addShape(pres.shapes.LINE, { x: x - 0.1, y: 0.9, w: 0, h: 0.85, line: { color: LINE, width: 0.75 } });
      tx(s, [{ text: n, options: { fontSize: 22, bold: true, color: INK } }, { text: u, options: { fontSize: 11, bold: true, color: INK } }],
        { x, y: 0.82, w: sw - 0.15, h: 0.55, valign: "bottom" });
      tx(s, l, { x, y: 1.4, w: sw - 0.15, h: 0.3, fontSize: 11, color: MUTE });
    });
    tx(s, "Mars 2025 매출 650억 달러+ · 어소시에이트 17만 명+ (Kellanova 합산)",
      { x: sx0, y: 1.78, w: 12.73 - sx0, h: 0.28, fontSize: 10, color: ADV });

    // horizontal timeline
    const ly = 2.62, n = MK.timeline.length, cw = 12.13 / n;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6 + cw * (n - 1), y: 2.3, w: cw, h: 1.45, fill: { color: EXE_T }, line: { type: "none" }, objectName: "now" });
    s.addShape(pres.shapes.LINE, { x: 0.6, y: ly, w: 12.13, h: 0, line: { color: INK, width: 1.25 } });
    MK.timeline.forEach(([yr, t], i) => {
      const x = 0.6 + i * cw, last = i === n - 1;
      s.addShape(pres.shapes.OVAL, { x: x + 0.15, y: ly - 0.08, w: 0.16, h: 0.16, fill: { color: last ? EXE : INK }, line: { color: WHITE, width: 1.5 } });
      tx(s, yr, { x: x + 0.15, y: ly + 0.18, w: cw - 0.25, h: 0.32, fontSize: 14, bold: true, color: last ? EXE : INK });
      tx(s, t, { x: x + 0.15, y: ly + 0.52, w: cw - 0.3, h: 0.55, fontSize: 10, color: last ? INK : MUTE, bold: last, valign: "top", lineSpacingMultiple: 1.0 });
    });

    // three columns
    const ty = 4.05, g = 0.35, w = (12.13 - g * 2) / 3, bh = 2.75;
    const head = (x, k, t) => {
      tx(s, [{ text: k + "  ", options: { color: EXE, bold: true } }, { text: t, options: { color: INK, bold: true } }],
        { x, y: ty, w, h: 0.32, fontSize: 13, valign: "middle" });
      s.addShape(pres.shapes.LINE, { x, y: ty + 0.38, w, h: 0, line: { color: INK, width: 1.25 } });
    };
    // 무엇을
    const x1 = 0.6;
    head(x1, "WHAT", "브랜드 포트폴리오");
    const base = MK.portfolio.filter((p) => !p.n), added = MK.portfolio.filter((p) => p.n);
    s.addShape(pres.shapes.RECTANGLE, { x: x1, y: ty + 0.52, w, h: 1.42, fill: { color: BG2 }, line: { type: "none" } });
    tx(s, "기존", { x: x1 + 0.15, y: ty + 0.6, w: 1, h: 0.25, fontSize: 10, bold: true, color: ADV });
    tx(s, base.map((p, i) => ({ text: `${p.c}  `, options: { bold: true, color: p.out ? "A7AEBB" : MUTE } }))
      .flatMap((r, i) => [r, { text: base[i].b + (base[i].out ? " (범위 외)" : ""), options: { bold: true, color: base[i].out ? "A7AEBB" : INK, breakLine: i < base.length - 1 } }]),
      { x: x1 + 0.15, y: ty + 0.86, w: w - 0.3, h: 1.05, fontSize: 10, valign: "top", lineSpacingMultiple: 1.12 });
    s.addShape(pres.shapes.RECTANGLE, { x: x1, y: ty + 2.04, w, h: 0.71, fill: { color: EXE_T }, line: { type: "none" } });
    tx(s, "+ Kellanova", { x: x1 + 0.15, y: ty + 2.1, w: 1.5, h: 0.25, fontSize: 10, bold: true, color: EXE });
    tx(s, added.flatMap((p, i) => [{ text: `${p.c}  `, options: { bold: true, color: MUTE } }, { text: p.b + (i === 0 ? "     " : ""), options: { bold: true, color: INK } }]),
      { x: x1 + 0.15, y: ty + 2.38, w: w - 0.3, h: 0.3, fontSize: 11, valign: "top" });

    // 누가
    const x2 = 0.6 + w + g;
    head(x2, "WHO", "리더십");
    tx(s, [
      { text: "이두호 대표이사", options: { fontSize: 15, bold: true, color: INK, breakLine: true } },
      { text: "2024.06 선임 · 켈로그 · 프링글스 포함 통합 사업 총괄", options: { fontSize: 10, color: EXE, breakLine: true } },
      { text: "바이어스도르프 · 유니레버 · 다이슨 코리아\n페르페티 반 멜 동북아 총괄(2021~)", options: { fontSize: 10, color: MUTE } },
    ], { x: x2, y: ty + 0.52, w, h: 1.15, valign: "top", paraSpaceAfter: 4 });
    s.addShape(pres.shapes.RECTANGLE, { x: x2, y: ty + 1.75, w, h: 1.0, fill: { color: INK }, line: { type: "none" } });
    tx(s, [
      { text: "“이번 변화는 한국에서 마즈가 새로운 단계로 나아가는 중요한 이정표”", options: { fontSize: 12, bold: true, color: WHITE, breakLine: true } },
      { text: "2026.09 첫 통합 타운홀", options: { fontSize: 10, color: "FFB49E" } },
    ], { x: x2 + 0.2, y: ty + 1.75, w: w - 0.4, h: 1.0, valign: "middle", paraSpaceAfter: 3 });

    // 어떻게
    const x3 = 0.6 + (w + g) * 2;
    head(x3, "HOW", "The Five Principles");
    MK.principles.forEach(([L, en, ko, d], i) => {
      const y = ty + 0.52 + i * 0.45, mut = L === "M";
      s.addShape(pres.shapes.RECTANGLE, { x: x3, y: y + 0.04, w: 0.34, h: 0.34, fill: { color: mut ? EXE : INK }, line: { type: "none" } });
      tx(s, L, { x: x3, y: y + 0.04, w: 0.34, h: 0.34, fontSize: 12, bold: true, color: WHITE, align: "center", valign: "middle" });
      tx(s, [{ text: en + "  ", options: { bold: true, color: mut ? EXE : INK } }, { text: d, options: { color: MUTE } }],
        { x: x3 + 0.45, y, w: w - 0.45, h: 0.42, fontSize: 10.5, valign: "middle" });
    });

    tx(s, MK.source, { x: 0.6, y: 6.97, w: 10, h: 0.26, fontSize: 10, color: MUTE, valign: "middle" });
    s.addNotes("Mars Korea 이해 B안(스토리형). 상단 연혁을 가로로 펼치고 2026.09 통합을 '지금'으로 강조했습니다. 하단은 WHAT(포트폴리오: 기존 + Kellanova) · WHO(리더십) · HOW(5대 원칙)입니다. Mutuality는 1947년 포레스트 마즈 시니어가 정의한 마즈 고유의 가치라 주황으로 강조했습니다.");
  }

  // ════════════════════════════════════════════════════
  // Mars Korea — 사회공헌 · 수상 · 대외활동 (최근 3년)
  // ════════════════════════════════════════════════════
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "Mars Korea 이해" });
    mkHeader(s, "사람과 반려동물, 두 축으로 이어온 한국마즈의 나눔",
      "최근 3년(2024~2026) 사회공헌 · 수상 · 대외활동");

    // stats
    const stats = [
      [[["90", 28], ["억 원", 14]], "푸드뱅크 제품 기부 · 20년 누적"],
      [[["3.5", 28], ["억 원", 14]], "월드비전 아침머꼬 후원 · 5년 누적"],
      [[["10", 28], ["%", 14]], "위스카스 판매 중량 적립 · 2026"],
    ];
    const sg = 0.3, sw = (8.2 - sg * 2) / 3, sy = 1.98;
    stats.forEach(([num, lab], i) => {
      const x = 0.6 + i * (sw + sg);
      s.addShape(pres.shapes.LINE, { x, y: sy, w: sw, h: 0, line: { color: INK, width: 1.25 } });
      tx(s, num.map(([t, f]) => ({ text: t, options: { fontSize: f, bold: true, color: INK } })), { x, y: sy + 0.1, w: sw, h: 0.55, valign: "bottom" });
      tx(s, lab, { x, y: sy + 0.7, w: sw, h: 0.3, fontSize: 11, color: MUTE });
    });

    // CSR two sub-columns
    const ry = 3.35, cw = (8.2 - 0.3) / 2;
    const items = [
      { h: "아동 · 취약계층", c: ADV, list: [
        ["2022~", "월드비전 '아침머꼬' 후원", "2026년 6,000만 원으로 확대 · 서울 초 · 중학교 7곳 아동 73명 아침 지원"],
        ["2025", "아침머꼬 키트 2,000세트", "결식 우려 아동 · 청소년에 직접 제작 · 전달"],
        ["2025.10", "푸드뱅크 임직원 봉사", "스니커즈 · 트윅스 · BE-KIND 등 제품 기부, '사랑의 나눔 꾸러미' 제작"],
      ] },
      { h: "반려동물", c: EXE, list: [
        ["2026", "반려동물 정원 '댕댕파크' 조성", "서울국제정원박람회 기업동행정원 · 양재 매헌시민의숲, 임직원 봉사로 관리"],
        ["2026.08", "위스카스 '고양이의 날' 캠페인", "판매 중량 10% 적립 → 대한수의사회 · 고양이 보호단체 디어레이 전달"],
        ["2026", "시저 댕댕파크 체험 행사", "반려인 소비자 300여 명 참여"],
      ] },
    ];
    items.forEach((col, ci) => {
      const x = 0.6 + ci * (cw + 0.3);
      tx(s, [{ text: "사회공헌  ", options: { color: MUTE } }, { text: col.h, options: { color: col.c, bold: true } }],
        { x, y: ry, w: cw, h: 0.32, fontSize: 13, valign: "middle" });
      s.addShape(pres.shapes.LINE, { x, y: ry + 0.38, w: cw, h: 0, line: { color: INK, width: 1.25 } });
      col.list.forEach(([d, t, desc], i) => {
        const y = ry + 0.5 + i * 0.82;
        tx(s, d, { x, y, w: 0.85, h: 0.3, fontSize: 11, bold: true, color: col.c });
        tx(s, t, { x: x + 0.9, y, w: cw - 0.9, h: 0.3, fontSize: 12, bold: true, color: INK });
        tx(s, desc, { x: x + 0.9, y: y + 0.3, w: cw - 0.9, h: 0.45, fontSize: 10, color: MUTE, valign: "top", lineSpacingMultiple: 1.05 });
      });
    });

    // Implication
    const iy = 6.3;
    s.addShape(pres.shapes.LINE, { x: 0.6, y: iy, w: 8.2, h: 0, line: { color: LINE, width: 0.75 } });
    tx(s, [
      { text: "PR 시사점  ", options: { bold: true, color: EXE } },
      { text: "20년간 이어온 나눔이 활동 · 브랜드별로 흩어져 있어, 하나의 기업 스토리로 엮을 여지가 큽니다", options: { color: INK } },
    ], { x: 0.6, y: iy + 0.08, w: 8.2, h: 0.45, fontSize: 11, valign: "middle" });

    // Right: awards
    const ax = 9.15, aw = 12.73 - ax;
    s.addShape(pres.shapes.RECTANGLE, { x: ax, y: 1.98, w: aw, h: 4.85, fill: { color: INK }, line: { type: "none" }, objectName: "awards" });
    tx(s, "수상 · 인정", { x: ax + 0.3, y: 2.15, w: aw - 0.6, h: 0.35, fontSize: 15, bold: true, color: WHITE });
    const aws = [
      ["2025.10", "보건복지부 장관상", "2025 푸드뱅크 나눔 페스티벌 우수 기부기업 · 20년간 90억 원 상당 제품 기부 공로"],
      ["2026.01", "2026 대한민국 퍼스트브랜드 대상", "펫푸드(반려묘 습식사료) 부문 · 위스카스"],
      ["2026.11", "월드비전 '도너월' 등재", "아침머꼬 누적 후원 3억 원 돌파"],
    ];
    aws.forEach(([d, t, desc], i) => {
      const y = 2.75 + i * 1.3;
      if (i > 0) s.addShape(pres.shapes.LINE, { x: ax + 0.3, y: y - 0.15, w: aw - 0.6, h: 0, line: { color: "3A4256", width: 0.75 } });
      tx(s, d, { x: ax + 0.3, y, w: aw - 0.6, h: 0.28, fontSize: 11, bold: true, color: "FFB49E" });
      tx(s, t, { x: ax + 0.3, y: y + 0.28, w: aw - 0.6, h: 0.32, fontSize: 13, bold: true, color: WHITE });
      tx(s, desc, { x: ax + 0.3, y: y + 0.62, w: aw - 0.6, h: 0.5, fontSize: 10, color: "C9CFDB", valign: "top", lineSpacingMultiple: 1.05 });
    });

    tx(s, "출처: 뉴스1 · 이지경제 · 한국경제 · 데일리안 · HBN · 싱글리스트 · 서플 등 언론 보도(2025.10~2026.11) 종합",
      { x: 0.6, y: 6.97, w: 11, h: 0.26, fontSize: 10, color: MUTE, valign: "middle" });
    s.addNotes("한국마즈 사회공헌 · 수상 · 대외활동(최근 3년). 모두 언론 보도로 확인된 내용만 넣었습니다. 2023년 대한수의사회 사료 10톤 기부, 2023년 11월 그리니즈 기부 등은 3년 범위 밖이라 제외했습니다. 'PR 시사점'은 제안사 해석이므로 필요 시 삭제하세요.");
  }

  // ════════════════════════════════════════════════════
  // Mars Korea — 사회공헌 · 수상 B안 (분야 × 시기 매트릭스)
  // ════════════════════════════════════════════════════
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "Mars Korea 이해" });
    mkHeader(s, "사람과 반려동물, 두 축으로 이어온 한국마즈의 나눔",
      "최근 3년 사회공헌 · 수상 · 대외활동, 분야와 시기로 정리");

    const L = 0.6, labW = 1.85, gx = L + labW, cols = ["상시", "2025", "2026"];
    const cw = (12.73 - gx) / 3, hy = 2.05;
    cols.forEach((c, i) => {
      tx(s, c, { x: gx + i * cw + 0.12, y: hy, w: cw - 0.2, h: 0.32, fontSize: 13, bold: true,
        color: i === 2 ? EXE : INK, valign: "bottom" });
    });
    s.addShape(pres.shapes.LINE, { x: L, y: hy + 0.4, w: 12.13, h: 0, line: { color: INK, width: 1.25 } });

    const lanes = [
      { n: "아동 · 취약계층", c: ADV, cells: [
        [["푸드뱅크 제품 기부", "20년 90억 원 상당"], ["월드비전 '아침머꼬' 후원", "2022~"]],
        [["아침머꼬 키트 2,000세트", "제작 · 전달"], ["푸드뱅크 임직원 봉사", "10월"]],
        [["아침머꼬 후원 6,000만 원", "10월 확대"], ["누적 후원 3.5억 원", "서울 아동 73명 지원"]],
      ] },
      { n: "반려동물", c: EXE, cells: [
        [["유기동물 봉사", "사료 후원"]],
        [],
        [["반려동물 정원 '댕댕파크'", "기업동행정원"], ["위스카스 '고양이의 날'", "8~9월 기부"], ["시저 댕댕파크 체험", "300여 명"]],
      ] },
      { n: "수상 · 인정", c: INK, award: true, cells: [
        [],
        [["보건복지부 장관상", "10월"]],
        [["퍼스트브랜드 대상(위스카스)", "1월"], ["월드비전 '도너월' 등재", "11월"]],
      ] },
    ];
    const chipH = 0.36, chipG = 0.07, pad = 0.12;
    let y = hy + 0.4;
    lanes.forEach((ln, li) => {
      const maxN = Math.max(...ln.cells.map((c) => c.length), 1);
      const h = pad * 2 + maxN * chipH + (maxN - 1) * chipG;
      if (li % 2 === 1) s.addShape(pres.shapes.RECTANGLE, { x: L, y, w: 12.13, h, fill: { color: BG2 }, line: { type: "none" } });
      s.addShape(pres.shapes.RECTANGLE, { x: L + 0.05, y: y + pad + 0.07, w: 0.16, h: 0.16, fill: { color: ln.c }, line: { type: "none" } });
      tx(s, ln.n, { x: L + 0.32, y: y + pad, w: labW - 0.35, h: 0.3, fontSize: 13, bold: true, color: INK, valign: "middle" });
      ln.cells.forEach((cell, ci) => {
        cell.forEach(([t, d], k) => {
          const x = gx + ci * cw + 0.12, yy = y + pad + k * (chipH + chipG), w = cw - 0.24;
          s.addShape(pres.shapes.RECTANGLE, { x, y: yy, w, h: chipH,
            fill: { color: ln.award ? INK : WHITE }, line: ln.award ? { type: "none" } : { color: ln.c, width: 0.75 } });
          tx(s, [
            { text: t, options: { bold: true, color: ln.award ? WHITE : INK } },
            { text: "   " + d, options: { color: ln.award ? "FFB49E" : MUTE, fontSize: 10 } },
          ], { x: x + 0.14, y: yy, w: w - 0.2, h: chipH, fontSize: 11, valign: "middle" });
        });
      });
      y += h;
      s.addShape(pres.shapes.LINE, { x: L, y, w: 12.13, h: 0, line: { color: li === lanes.length - 1 ? INK : LINE, width: li === lanes.length - 1 ? 1.25 : 0.75 } });
    });

    // flow arrow hint under time header
    tx(s, [
      { text: "PR 시사점  ", options: { bold: true, color: EXE } },
      { text: "꾸준한 상시 활동이 잘 드러나지 않고, 최근 활동은 반려동물 쪽에 몰려 있어 스낵 브랜드와 연결된 기업 스토리 설계가 필요합니다", options: { color: INK } },
    ], { x: L, y: y + 0.15, w: 12.13, h: 0.45, fontSize: 11, valign: "middle" });

    tx(s, "출처: 뉴스1 · 이지경제 · 한국경제 · 데일리안 · HBN · 싱글리스트 · 서플 등 언론 보도(2025.10~2026.11) 종합",
      { x: 0.6, y: 6.97, w: 11, h: 0.26, fontSize: 10, color: MUTE, valign: "middle" });
    s.addNotes("사회공헌 B안(매트릭스형). 세로는 분야(아동 · 취약계층 / 반려동물 / 수상 · 인정), 가로는 시기(상시 / 2025 / 2026)입니다. 2026년 칸에 활동이 몰려 있어 최근 활동이 늘었다는 점이 한눈에 보입니다. 모두 언론 보도로 확인된 내용이며, 'PR 시사점'은 제안사 해석입니다.");
  }

  // ════════════════════════════════════════════════════
  // 과제 이해 — 공통 데이터
  // ════════════════════════════════════════════════════
  const phImg = async (w, h, label) => {
    const W = Math.round(w * 150), H = Math.round(h * 150);
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}">
      <defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0" stop-color="#DDE1E8"/><stop offset="1" stop-color="#C9CED8"/></linearGradient></defs>
      <rect width="100%" height="100%" fill="url(#g)"/>
    </svg>`;
    return "image/png;base64," + (await sharp(Buffer.from(svg)).png().toBuffer()).toString("base64");
  };
  const PH_LABEL = "제품 이미지 영역 · 우클릭 › 그림 바꾸기";
  const portfolio = [
    { cat: "초콜릿", b: ["Snickers", "M&M's", "Twix", "Dove", "Maltesers"] },
    { cat: "아이스크림 바", b: ["Snickers", "Twix"] },
    { cat: "GMFC 껌·민트·과일맛 과자", b: ["Eclipse", "Skittles"] },
    { cat: "시리얼·에너지바", b: ["Kellogg's"], k: true },
    { cat: "견과류 바", b: ["BE-KIND"] },
    { cat: "짭짤한 스낵", b: ["Pringles"], k: true },
  ];
  const ctx = [
    { lab: "배경", en: "Why now", h: "Kellanova 인수로, 대표 브랜드가 한 회사에",
      d: "Snickers · M&M's · Kellogg's · Pringles 등 대표 브랜드를 Mars Korea가 함께 운영하는 새로운 단계" },
    { lab: "과제", en: "What", h: "기업 대외협력팀의 일원이 될 전략적 PR 파트너",
      d: "마케팅팀 · 관련 부서와 긴밀히 협업해 기업 PR과 스낵 브랜드 PR을 통합 수행" },
    { lab: "목표", en: "Goal", h: "브랜드의 강점을 장기적인 기업 평판으로",
      d: "Mars Korea가 국내에서 존중받는 기업으로 자리매김" },
  ];
  const keywords = ["통합 PR", "내부 파트너십", "장기 평판"];

  // ════════════════════════════════════════════════════
  // 과제 이해 C안 — 목표(상단) ← 배경 3열 수렴 (상황 → 필요)
  // ════════════════════════════════════════════════════
  pres.addSection({ title: "과제 이해" });
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "과제 이해" });
    s.addImage({ data: await phImg(13.333, 7.5, ""), x: 0, y: 0, w: 13.333, h: 7.5, transparency: 78,
      altText: "Mars Korea 제품 이미지", objectName: "product-bg-C" });
    tx(s, "과제 이해", { x: 0.6, y: 0.5, w: 4, h: 0.3, fontSize: 12, bold: true, color: EXE });

    // Goal
    s.addShape(pres.shapes.RECTANGLE, { x: 6.117, y: 0.85, w: 1.1, h: 0.38, fill: { color: INK }, line: { type: "none" } });
    tx(s, "목표", { x: 6.117, y: 0.85, w: 1.1, h: 0.38, fontSize: 13, bold: true, color: WHITE, align: "center", valign: "middle" });
    tx(s, "각 브랜드의 강점을 장기적인 기업 평판으로 이어가", { x: 0.6, y: 1.4, w: 12.13, h: 0.5,
      fontSize: 22, bold: true, color: INK, align: "center", valign: "middle" });
    tx(s, "Mars Korea가 국내에서 존중받는 기업으로 자리매김", { x: 0.6, y: 1.92, w: 12.13, h: 0.6,
      fontSize: 27, bold: true, color: EXE, align: "center", valign: "middle" });

    // Up arrow (converge)
    s.addShape(pres.shapes.UP_ARROW, { x: 5.17, y: 2.72, w: 3.0, h: 1.4, fill: { color: WHITE, transparency: 15 },
      line: { color: "C3C8D1", width: 1 }, objectName: "converge-arrow" });

    // Label
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 3.72, w: 1.55, h: 0.38, fill: { color: INK }, line: { type: "none" } });
    tx(s, "배경 및 과제", { x: 0.6, y: 3.72, w: 1.55, h: 0.38, fontSize: 13, bold: true, color: WHITE, align: "center", valign: "middle" });

    const cols = [
      { t: "인수 이후 새로운 단계",
        f: "Mars의 Kellanova 인수로 Snickers · M&M's · Kellogg's · Pringles 등 대표 브랜드를 한 회사에서 운영",
        n: "브랜드를 하나의 기업 스토리로\n묶는 커뮤니케이션 필요" },
      { t: "6개 카테고리 스낵 브랜드",
        f: "초콜릿 · 아이스크림 바 · GMFC · 시리얼·에너지바 · 견과류 바 · 짭짤한 스낵",
        n: "기업 PR과 스낵 브랜드 PR의\n통합 운영 필요" },
      { t: "기업 대외협력팀의 일원",
        f: "마케팅팀 및 관련 부서와 긴밀히 협업하며 기업 PR을 함께 수행",
        n: "Brief 대응을 넘어 팀처럼 일하는\n전략적 PR 파트너 필요" },
    ];
    const gap = 0.35, cw = (12.13 - gap * 2) / 3, fy = 4.28, fh = 1.25, ny = fy + fh + 0.28, nh = 1.0;
    cols.forEach((c, i) => {
      const x = 0.6 + i * (cw + gap);
      s.addShape(pres.shapes.RECTANGLE, { x, y: fy, w: cw, h: fh, fill: { color: WHITE, transparency: 8 },
        line: { color: "C3C8D1", width: 0.75 }, objectName: `fact-${i + 1}` });
      tx(s, c.t, { x: x + 0.25, y: fy + 0.15, w: cw - 0.5, h: 0.3, fontSize: 12, bold: true, color: EXE, align: "center" });
      tx(s, c.f, { x: x + 0.25, y: fy + 0.48, w: cw - 0.5, h: 0.65, fontSize: 12, color: INK, align: "center",
        valign: "top", lineSpacingMultiple: 1.12 });
      s.addShape(pres.shapes.ISOSCELES_TRIANGLE, { x: x + cw / 2 - 0.14, y: fy + fh + 0.06, w: 0.28, h: 0.16, rotate: 180,
        fill: { color: "9AA1AF" }, line: { type: "none" } });
      s.addShape(pres.shapes.RECTANGLE, { x, y: ny, w: cw, h: nh, fill: { color: INK }, line: { type: "none" },
        objectName: `need-${i + 1}` });
      tx(s, c.n, { x: x + 0.2, y: ny, w: cw - 0.4, h: nh, fontSize: 15, bold: true, color: WHITE, align: "center",
        valign: "middle", lineSpacingMultiple: 1.1 });
    });

    s.addNotes("과제 이해 C안. 상단에 RFP의 목표, 하단에 배경 3가지를 '상황 → 필요한 것'으로 정리하고, 가운데 화살표로 세 가지가 하나의 목표로 모이는 구조를 보여줍니다. 배경 이미지는 자리 표시용입니다. 우클릭 › 그림 바꾸기로 제품 이미지를 넣고 투명도 75~85%를 권장합니다.");
  }

  // ════════════════════════════════════════════════════
  // 과제 이해 D안 — 두 회사의 브랜드 → Mars Korea → 평판의 계단
  // ════════════════════════════════════════════════════
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "과제 이해" });
    tx(s, "과제 이해", { x: 0.6, y: 0.5, w: 4, h: 0.3, fontSize: 12, bold: true, color: EXE });
    tx(s, "두 회사의 브랜드를, 하나의 기업 평판으로", { x: 0.6, y: 0.82, w: 12.1, h: 0.6, fontSize: 28, bold: true, color: INK });
    tx(s, "Mars의 Kellanova 인수 이후, Mars Korea가 맞이한 새로운 단계", { x: 0.6, y: 1.45, w: 12.1, h: 0.35, fontSize: 14, color: MUTE });

    const chips = (list, x0, y0, maxW, color, fill) => {
      let x = x0, y = y0;
      list.forEach((b) => {
        const w = 0.32 + b.length * 0.09;
        if (x + w > x0 + maxW) { x = x0; y += 0.42; }
        s.addShape(pres.shapes.RECTANGLE, { x, y, w, h: 0.34, fill: { color: fill }, line: { color, width: 0.75 } });
        tx(s, b, { x, y, w, h: 0.34, fontSize: 11, bold: true, color, align: "center", valign: "middle" });
        x += w + 0.08;
      });
    };
    // Group boxes
    const gx = 0.6, gw = 4.15;
    s.addShape(pres.shapes.RECTANGLE, { x: gx, y: 2.1, w: gw, h: 1.95, fill: { color: ADV_T }, line: { type: "none" }, objectName: "group-mars" });
    tx(s, [
      { text: "Mars", options: { bold: true, color: ADV } },
      { text: "   기존 브랜드", options: { color: MUTE, fontSize: 10 } },
    ], { x: gx + 0.25, y: 2.22, w: gw - 0.4, h: 0.35, fontSize: 14, valign: "middle" });
    chips(["Snickers", "M&M's", "Twix", "Dove", "Maltesers", "Eclipse", "Skittles", "BE-KIND"], gx + 0.25, 2.7, gw - 0.45, ADV, WHITE);

    s.addShape(pres.shapes.RECTANGLE, { x: gx, y: 4.25, w: gw, h: 1.3, fill: { color: EXE_T }, line: { type: "none" }, objectName: "group-kellanova" });
    tx(s, [
      { text: "Kellanova", options: { bold: true, color: EXE } },
      { text: "   인수로 합류한 브랜드", options: { color: MUTE, fontSize: 10 } },
    ], { x: gx + 0.25, y: 4.37, w: gw - 0.4, h: 0.35, fontSize: 14, valign: "middle" });
    chips(["Kellogg's", "Pringles"], gx + 0.25, 4.85, gw - 0.45, EXE, WHITE);

    // converge lines → circle
    const ccx = 6.45, ccy = 3.82, d = 1.95;
    s.addShape(pres.shapes.LINE, { x: gx + gw + 0.08, y: 3.07, w: ccx - d / 2 - (gx + gw + 0.08) - 0.05, h: 0.55,
      line: { color: ADV, width: 1.5, endArrowType: "triangle" } });
    s.addShape(pres.shapes.LINE, { x: gx + gw + 0.08, y: 4.05, w: ccx - d / 2 - (gx + gw + 0.08) - 0.05, h: 0.85, flipV: true,
      line: { color: EXE, width: 1.5, endArrowType: "triangle" } });
    s.addShape(pres.shapes.OVAL, { x: ccx - d / 2, y: ccy - d / 2, w: d, h: d, fill: { color: INK }, line: { type: "none" }, objectName: "mars-korea" });
    tx(s, [
      { text: "Mars Korea", options: { bold: true, color: WHITE, fontSize: 19, breakLine: true } },
      { text: "대표 브랜드를\n한 회사에서 운영", options: { color: "FFB49E", fontSize: 11 } },
    ], { x: ccx - d / 2, y: ccy - d / 2, w: d, h: d, align: "center", valign: "middle", paraSpaceAfter: 4 });

    // arrow to steps
    const sx0 = 8.0;
    const ay = 4.75, ax = ccx + Math.sqrt((d / 2) ** 2 - (ay - ccy) ** 2) + 0.06;
    s.addShape(pres.shapes.LINE, { x: ax, y: ay, w: sx0 - ax - 0.08, h: 0,
      line: { color: INK, width: 1.5, endArrowType: "triangle" } });

    // ascending steps
    const steps = [
      { l: "브랜드 PR", t: "각 브랜드의\n강점", fill: ADV_T, c: INK, lc: ADV, h: 1.45 },
      { l: "기업 PR", t: "장기적인\n기업 평판", fill: ADV, c: WHITE, lc: "C9D2E6", h: 2.3 },
      { l: "목표", t: "국내에서\n존중받는 기업", fill: EXE, c: WHITE, lc: "FFE1D6", h: 3.2 },
    ];
    const sw = (12.73 - sx0 - 0.24) / 3, base = 5.55;
    steps.forEach((st, i) => {
      const x = sx0 + i * (sw + 0.12), y = base - st.h;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: sw, h: st.h, fill: { color: st.fill }, line: { type: "none" }, objectName: `step-${i + 1}` });
      tx(s, st.l, { x: x + 0.18, y: y + 0.15, w: sw - 0.3, h: 0.28, fontSize: 11, bold: true, color: st.lc });
      tx(s, st.t, { x: x + 0.18, y: y + 0.45, w: sw - 0.3, h: 0.75, fontSize: 15, bold: true, color: st.c, valign: "top", lineSpacingMultiple: 1.08 });
    });

    // Bottom: required partner
    const by = 5.95;
    s.addShape(pres.shapes.LINE, { x: 0.6, y: by - 0.12, w: 12.13, h: 0, line: { color: INK, width: 1.25 } });
    tx(s, [
      { text: "요구되는", options: { breakLine: true } },
      { text: "PR 파트너" },
    ], { x: 0.6, y: by, w: 1.6, h: 0.85, fontSize: 14, bold: true, color: INK, valign: "middle" });
    const req = [
      { ic: IC.layerW, k: "통합", d: "기업 PR과 브랜드 PR을 함께 수행" },
      { ic: IC.handW, k: "협업", d: "대외협력팀 일원으로 유관 부서와 함께" },
      { ic: IC.trendW, k: "장기", d: "브랜드 성과를 기업 평판으로 축적" },
    ];
    const rx0 = 2.35, rw = (12.73 - rx0) / 3;
    req.forEach((r, i) => {
      const x = rx0 + i * rw;
      s.addShape(pres.shapes.OVAL, { x, y: by + 0.2, w: 0.46, h: 0.46, fill: { color: i === 2 ? EXE : INK }, line: { type: "none" } });
      s.addImage({ data: r.ic, x: x + 0.12, y: by + 0.32, w: 0.22, h: 0.22, altText: r.k });
      tx(s, [
        { text: r.k, options: { bold: true, color: INK, fontSize: 14, breakLine: true } },
        { text: r.d, options: { color: MUTE, fontSize: 11 } },
      ], { x: x + 0.6, y: by + 0.05, w: rw - 0.75, h: 0.8, valign: "middle", paraSpaceAfter: 2 });
    });

    s.addNotes("과제 이해 D안. 왼쪽은 Mars 기존 브랜드와 Kellanova 인수로 합류한 브랜드, 가운데는 이를 함께 운영하는 Mars Korea, 오른쪽은 '브랜드 강점 → 기업 평판 → 존중받는 기업'으로 올라가는 계단입니다. 하단은 RFP가 요구하는 파트너의 조건 3가지입니다. 브랜드 칩 자리에 각 브랜드 로고를 넣으면 이미지 효과가 커집니다(로고 사용은 클라이언트 가이드 확인).");
  }

  // ════════════════════════════════════════════════════
  // Slide 0 — WHY US (핵심 역량 3가지 + 팀 명단)
  // ════════════════════════════════════════════════════
  pres.addSection({ title: "핵심 역량" });
  {
    const s = pres.addSlide({ masterName: "TITLE_ONLY", sectionTitle: "핵심 역량" });
    header(s, "WHY US", "전략부터 실행까지, 시니어가 직접 책임집니다");

    const pillars = [
      { no: "01", en: "Strategy & Execution", ic: IC.linkW, c: ADV,
        h: "전략과 실행이 끊기지 않는\n통합 PR팀",
        d: "전략을 설계한 인력이 실행에 직접 참여해, 기획 의도가 현장까지 그대로 이어집니다" },
      { no: "02", en: "Senior Expertise", ic: IC.tieW, c: INK,
        h: "시니어가 직접 판단하고\n움직이는 전담 체제",
        d: "풍부한 경력과 전략적 판단력을 갖춘 시니어 중심의 전담 인력으로 구성됩니다" },
      { no: "03", en: "Industry & Corporate PR", ic: IC.bldgW, c: EXE,
        h: "FMCG 산업 이해와\n기업 PR 전문성",
        d: "FMCG 산업 이해를 바탕으로 기업 평판·브랜드 PR·이슈 관리까지 아우릅니다" },
    ];
    const x0 = 0.6, gap = 0.3, w = (12.13 - gap * 2) / 3, y = 1.85, h = 3.15;
    pillars.forEach((p, i) => {
      const x = x0 + i * (w + gap);
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.1, fill: { color: WHITE },
        line: { color: LINE, width: 0.75 }, objectName: `pillar-${p.no}`,
        shadow: { type: "outer", color: "000000", opacity: 0.07, blur: 8, offset: 2, angle: 90 } });
      tx(s, p.no, { x: x + 0.35, y: y + 0.25, w: 1.4, h: 0.75, fontSize: 40, bold: true, color: p.c, valign: "middle" });
      s.addShape(pres.shapes.OVAL, { x: x + w - 0.95, y: y + 0.32, w: 0.6, h: 0.6, fill: { color: p.c }, line: { type: "none" } });
      s.addImage({ data: p.ic, x: x + w - 0.8, y: y + 0.47, w: 0.3, h: 0.3, altText: p.en });
      tx(s, p.en, { x: x + 0.35, y: y + 1.1, w: w - 0.7, h: 0.3, fontSize: 12, bold: true, color: p.c, charSpacing: 1 });
      tx(s, p.h, { x: x + 0.35, y: y + 1.45, w: w - 0.7, h: 0.8, fontSize: 18, bold: true, color: INK,
        lineSpacingMultiple: 1.1, valign: "top" });
      tx(s, p.d, { x: x + 0.35, y: y + 2.3, w: w - 0.7, h: 0.6, fontSize: 12, color: MUTE,
        lineSpacingMultiple: 1.15, valign: "top" });
    });

    // Team strip — names + roles
    const ty = 5.35, th = 1.35;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: ty, w: 12.13, h: th, rectRadius: 0.1, fill: { color: INK },
      line: { type: "none" }, objectName: "team-strip" });
    tx(s, [
      { text: "TEAM", options: { fontSize: 11, bold: true, color: "FFB49E", charSpacing: 3, breakLine: true } },
      { text: "5인 전담팀", options: { fontSize: 17, bold: true, color: WHITE } },
    ], { x: 0.95, y: ty, w: 1.6, h: th, valign: "middle", paraSpaceAfter: 2 });
    const ADV_L = "A9B8D6", EXE_L = "FFB49E";
    const team = [
      { n: "윤용로", r: [["전략 자문", ADV_L]] },
      { n: "박수진", r: [["전략 자문", ADV_L]] },
      { n: "강나형", r: [["전략 자문", ADV_L], [" + ", "8C95A8"], ["실행", EXE_L]] },
      { n: "박혜미", r: [["실행", EXE_L]] },
      { n: "손영은", r: [["실행", EXE_L]] },
    ];
    const nx0 = 2.75, nw = (12.45 - nx0) / 5;
    team.forEach((m, i) => {
      const x = nx0 + i * nw;
      if (i > 0) s.addShape(pres.shapes.LINE, { x: x - 0.1, y: ty + 0.38, w: 0, h: th - 0.76, line: { color: "3A4256", width: 0.75 } });
      tx(s, m.n, { x, y: ty + 0.3, w: nw - 0.2, h: 0.48, fontSize: 20, bold: true, color: WHITE, valign: "middle" });
      tx(s, m.r.map(([t, c]) => ({ text: t, options: { color: c } })),
        { x, y: ty + 0.8, w: nw - 0.2, h: 0.3, fontSize: 12, bold: true, valign: "middle" });
    });

    s.addNotes("핵심 역량 요약. 01 구조(전략-실행 연결), 02 인력(시니어 전담), 03 전문 분야(FMCG·기업 PR)의 순서로, '어떻게 일하는가 → 누가 하는가 → 무엇을 잘하는가'를 따라 읽히도록 배치했습니다. 하단에 5인 명단과 역할을 배치했습니다.");
  }

  // ════════════════════════════════════════════════════
  // Slide 0-B — WHY US 대안 (에디토리얼형)
  // ════════════════════════════════════════════════════
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "핵심 역량" });

    // ── Left: headline + staircase team
    tx(s, "핵심 역량", { x: 0.6, y: 0.6, w: 4.3, h: 0.3, fontSize: 12, bold: true, color: EXE });
    tx(s, "전략부터 실행까지,\n시니어가 직접\n책임집니다", { x: 0.6, y: 1.0, w: 4.5, h: 1.95,
      fontSize: 34, bold: true, color: INK, lineSpacingMultiple: 1.08, valign: "top", objectName: "headline" });

    const L = 0.6, colW = 2.15, R = L + colW, W = colW * 2; // two columns, 4.3" total
    const hy = 3.7;
    tx(s, "전략 자문", { x: L, y: hy, w: colW, h: 0.3, fontSize: 11, bold: true, color: ADV, valign: "bottom" });
    tx(s, "실행", { x: R + 0.15, y: hy, w: colW - 0.15, h: 0.3, fontSize: 11, bold: true, color: EXE, valign: "bottom" });
    s.addShape(pres.shapes.LINE, { x: L, y: hy + 0.38, w: W, h: 0, line: { color: INK, width: 1.25 } });
    s.addShape(pres.shapes.LINE, { x: R, y: hy + 0.38, w: 0, h: 2.6, line: { color: LINE, width: 0.75 } });

    const rows = [["윤용로", "L"], ["박수진", "L"], ["강나형", "B"], ["박혜미", "R"], ["손영은", "R"]];
    const ry0 = hy + 0.5, rh = 0.5;
    rows.forEach(([n, side], i) => {
      const y = ry0 + i * rh;
      if (side === "B") {
        s.addShape(pres.shapes.RECTANGLE, { x: L, y: y + 0.03, w: W, h: rh - 0.06, fill: { color: EXE },
          line: { type: "none" }, objectName: "bridge-row" });
        tx(s, n, { x: L + 0.15, y, w: 1.5, h: rh, fontSize: 16, bold: true, color: WHITE, valign: "middle" });
        tx(s, "전략 자문 + 실행 겸임", { x: L + 1.6, y, w: W - 1.75, h: rh, fontSize: 11, bold: true, color: WHITE,
          align: "right", valign: "middle" });
      } else {
        const x = side === "L" ? L : R + 0.15;
        tx(s, n, { x, y, w: colW - 0.15, h: rh, fontSize: 16, bold: true, color: INK, valign: "middle" });
      }
    });

    // ── Right: three editorial rows
    const X = 5.75, RW = 12.73 - X, top = 0.75, h = 2.0;
    s.addShape(pres.shapes.LINE, { x: X, y: top, w: RW, h: 0, line: { color: INK, width: 1.25 } });
    const items = [
      { no: "01", en: "Strategy & Execution", t: "전략과 실행이 끊기지 않는 통합 PR팀",
        d: "전략을 설계한 인력이 실행 단계까지 직접 참여합니다.",
        tags: ["자문 3인", "실행 3인", "1인 겸임"] },
      { no: "02", en: "Senior Expertise", t: "시니어가 직접 판단하고 움직이는 전담 체제",
        d: "풍부한 경력과 전략적 판단력을 갖춘 인력이 전담합니다.",
        tags: ["시니어 중심", "전담 배치"] },
      { no: "03", en: "Industry & Corporate PR", t: "FMCG 산업 이해와 기업 PR 전문성",
        d: "산업 맥락을 이해한 상태에서 평판·브랜드·이슈를 함께 다룹니다.",
        tags: ["FMCG", "기업 평판", "브랜드 PR", "이슈 관리"] },
    ];
    items.forEach((it, i) => {
      const y = top + i * h;
      tx(s, it.no, { x: X, y: y + 0.22, w: 1.0, h: 0.6, fontSize: 30, bold: true, color: EXE, valign: "top" });
      tx(s, it.en, { x: X + 1.15, y: y + 0.25, w: RW - 1.15, h: 0.28, fontSize: 11, color: MUTE, valign: "top" });
      tx(s, it.t, { x: X + 1.15, y: y + 0.55, w: RW - 1.15, h: 0.5, fontSize: 20, bold: true, color: INK, valign: "top" });
      tx(s, it.d, { x: X + 1.15, y: y + 1.07, w: RW - 1.15, h: 0.32, fontSize: 13, color: MUTE, valign: "top" });
      let tx0 = X + 1.15;
      it.tags.forEach((t) => {
        const tw = 0.26 + t.length * 0.13;
        s.addShape(pres.shapes.RECTANGLE, { x: tx0, y: y + 1.5, w: tw, h: 0.3, fill: { color: WHITE },
          line: { color: "B9BEC8", width: 0.75 } });
        tx(s, t, { x: tx0, y: y + 1.5, w: tw, h: 0.3, fontSize: 10, color: INK, align: "center", valign: "middle" });
        tx0 += tw + 0.1;
      });
      s.addShape(pres.shapes.LINE, { x: X, y: y + h, w: RW, h: 0,
        line: { color: i === 2 ? INK : LINE, width: i === 2 ? 1.25 : 0.75 } });
    });

    s.addNotes("핵심 역량 B안(에디토리얼형). 카드·아이콘을 빼고 선과 여백만으로 정리했습니다. 왼쪽 명단은 위에서 아래로 '전략 자문 → 겸임 → 실행' 계단 구조로 배치해, 이름만 나열하지 않고 팀이 전략에서 실행으로 이어지는 흐름을 보여줍니다.");
  }

  // ════════════════════════════════════════════════════
  // Slide 1 — 조직도 A (계층형: 두 그룹 + 브리지)
  // ════════════════════════════════════════════════════
  pres.addSection({ title: "조직도" });
  {
    const s = pres.addSlide({ masterName: "TITLE_ONLY", sectionTitle: "조직도" });
    header(s, "ORGANIZATION", "전략과 실행이 하나로 연결된 팀 구조");

    const bandX = 0.6, bandW = 12.13, bandH = 2.0, y1 = 1.95, y2 = 4.55;
    // bands
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bandX, y: y1, w: bandW, h: bandH, rectRadius: 0.12,
      fill: { color: ADV_T }, line: { type: "none" }, objectName: "band-advisory" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bandX, y: y2, w: bandW, h: bandH, rectRadius: 0.12,
      fill: { color: EXE_T }, line: { type: "none" }, objectName: "band-execution" });

    // band labels
    const label = (y, ic, color, en, ko, desc) => {
      s.addShape(pres.shapes.OVAL, { x: 0.95, y: y + 0.32, w: 0.56, h: 0.56, fill: { color }, line: { type: "none" } });
      s.addImage({ data: ic, x: 1.08, y: y + 0.45, w: 0.3, h: 0.3, altText: en });
      tx(s, en, { x: 0.95, y: y + 1.0, w: 2.4, h: 0.28, fontSize: 10, bold: true, color, charSpacing: 2 });
      tx(s, ko, { x: 0.95, y: y + 1.26, w: 2.4, h: 0.38, fontSize: 18, bold: true, color: INK });
      tx(s, desc, { x: 0.95, y: y + 1.62, w: 2.4, h: 0.28, fontSize: 11, color: MUTE });
    };
    label(y1, IC.advW, ADV, "STRATEGIC ADVISORY", "전략 자문", "방향 설정 · 리스크 판단");
    label(y2, IC.exeW, EXE, "EXECUTION", "실행", "기획 · 운영 · 성과 관리");

    // member cards
    const cw = 2.5, ch = 1.15, cx1 = 3.55, cx2 = 6.2;
    personCard(s, cx1, y1 + (bandH - ch) / 2, cw, ch, "윤용로", ADV, "yun");
    personCard(s, cx2, y1 + (bandH - ch) / 2, cw, ch, "박수진", ADV, "park-sj");
    personCard(s, cx1, y2 + (bandH - ch) / 2, cw, ch, "박혜미", EXE, "park-hm");
    personCard(s, cx2, y2 + (bandH - ch) / 2, cw, ch, "손영은", EXE, "son");

    // bridge card spanning both bands
    const bx = 9.15, bw = 3.25, by = y1 + 0.3, bh = y2 + bandH - 0.3 - by;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bx, y: by, w: bw, h: bh, rectRadius: 0.1, fill: { color: INK },
      line: { type: "none" }, objectName: "card-bridge",
      shadow: { type: "outer", color: "000000", opacity: 0.22, blur: 10, offset: 3, angle: 90 } });
    // dual chips
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bx + 0.35, y: by + 0.35, w: 1.15, h: 0.34, rectRadius: 0.17,
      fill: { color: ADV }, line: { color: "8090B0", width: 0.75 } });
    tx(s, "전략 자문", { x: bx + 0.35, y: by + 0.35, w: 1.15, h: 0.34, fontSize: 11, bold: true, color: WHITE, align: "center", valign: "middle" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bx + 1.6, y: by + 0.35, w: 0.85, h: 0.34, rectRadius: 0.17,
      fill: { color: EXE }, line: { type: "none" } });
    tx(s, "실행", { x: bx + 1.6, y: by + 0.35, w: 0.85, h: 0.34, fontSize: 11, bold: true, color: WHITE, align: "center", valign: "middle" });

    s.addShape(pres.shapes.OVAL, { x: bx + 0.35, y: by + 1.0, w: 1.05, h: 1.05, fill: { color: "2A3142" },
      line: { color: "4A5368", width: 1 }, objectName: "photo-kang" });
    s.addImage({ data: IC.userW, x: bx + 0.62, y: by + 1.27, w: 0.5, h: 0.5, altText: "사진 자리" });
    tx(s, "강나형", { x: bx + 0.35, y: by + 2.25, w: bw - 0.6, h: 0.55, fontSize: 26, bold: true, color: WHITE });
    tx(s, "[직함 / 소속]", { x: bx + 0.35, y: by + 2.8, w: bw - 0.6, h: 0.3, fontSize: 11, color: "A9B1C2" });
    tx(s, "전략을 설계한 사람이\n실행 현장까지 직접 이끕니다", { x: bx + 0.35, y: by + 3.25, w: bw - 0.6, h: 0.7,
      fontSize: 13, color: WHITE, lineSpacingMultiple: 1.15 });

    // connector between bands: link badge in the gap
    s.addShape(pres.shapes.OVAL, { x: bx - 0.42, y: (y1 + bandH + y2) / 2 - 0.27, w: 0.54, h: 0.54,
      fill: { color: EXE }, line: { color: WHITE, width: 2 }, objectName: "link-badge" });
    s.addImage({ data: IC.linkW, x: bx - 0.29, y: (y1 + bandH + y2) / 2 - 0.14, w: 0.28, h: 0.28, altText: "연결" });
    tx(s, "두 그룹에 동시 소속된 연결 인력", { x: 5.0, y: (y1 + bandH + y2) / 2 - 0.17, w: 3.55, h: 0.34,
      fontSize: 11, color: MUTE, align: "right", valign: "middle", italic: true });

    s.addNotes("조직도 A(계층형). 상단은 전략 자문 그룹, 하단은 실행 그룹. 강나형은 두 그룹에 모두 속하므로 두 밴드를 가로지르는 카드로 배치해 '자문과 실행이 분리되지 않는다'는 메시지를 구조로 보여줍니다. [직함 / 소속]은 실제 정보로 교체하세요.");
  }

  // ════════════════════════════════════════════════════
  // Slide 2 — 조직도 B (교집합형)
  // ════════════════════════════════════════════════════
  {
    const s = pres.addSlide({ masterName: "TITLE_ONLY", sectionTitle: "조직도" });
    header(s, "ORGANIZATION · ALT", "자문과 실행의 교집합에 핵심 인력 배치");

    const d = 4.6, cy = 1.95, lx = 2.2, rx = lx + d - 1.55; // overlap 1.55"
    s.addShape(pres.shapes.OVAL, { x: lx, y: cy, w: d, h: d, fill: { color: ADV, transparency: 8 },
      line: { type: "none" }, objectName: "circle-advisory" });
    s.addShape(pres.shapes.OVAL, { x: rx, y: cy, w: d, h: d, fill: { color: EXE, transparency: 18 },
      line: { type: "none" }, objectName: "circle-execution" });

    // left circle content
    const lcx = lx + 0.55, rcx = rx + d - 0.55 - 2.2;
    tx(s, "STRATEGIC ADVISORY", { x: lcx, y: cy + 0.95, w: 2.2, h: 0.28, fontSize: 10, bold: true, color: "BFC9DC", charSpacing: 2 });
    tx(s, "전략 자문", { x: lcx, y: cy + 1.22, w: 2.2, h: 0.45, fontSize: 20, bold: true, color: WHITE });
    tx(s, [
      { text: "윤용로", options: { breakLine: true } },
      { text: "박수진" },
    ], { x: lcx, y: cy + 1.95, w: 2.2, h: 1.1, fontSize: 22, bold: true, color: WHITE, paraSpaceAfter: 6 });

    tx(s, "EXECUTION", { x: rcx, y: cy + 0.95, w: 2.2, h: 0.28, fontSize: 10, bold: true, color: "FFE1D6", charSpacing: 2, align: "right" });
    tx(s, "실행", { x: rcx, y: cy + 1.22, w: 2.2, h: 0.45, fontSize: 20, bold: true, color: WHITE, align: "right" });
    tx(s, [
      { text: "박혜미", options: { breakLine: true } },
      { text: "손영은" },
    ], { x: rcx, y: cy + 1.95, w: 2.2, h: 1.1, fontSize: 22, bold: true, color: WHITE, align: "right", paraSpaceAfter: 6 });

    // intersection badge
    const ix = rx + (lx + d - rx) / 2; // center x of overlap
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: ix - 0.85, y: cy + d / 2 - 0.75, w: 1.7, h: 1.5, rectRadius: 0.12,
      fill: { color: INK }, line: { color: WHITE, width: 1.5 }, objectName: "bridge-badge",
      shadow: { type: "outer", color: "000000", opacity: 0.3, blur: 8, offset: 2, angle: 90 } });
    tx(s, "강나형", { x: ix - 0.85, y: cy + d / 2 - 0.55, w: 1.7, h: 0.5, fontSize: 22, bold: true, color: WHITE, align: "center", valign: "middle" });
    tx(s, "자문 + 실행", { x: ix - 0.85, y: cy + d / 2 + 0.02, w: 1.7, h: 0.3, fontSize: 11, bold: true, color: "FFB49E", align: "center", valign: "middle" });
    tx(s, "[직함]", { x: ix - 0.85, y: cy + d / 2 + 0.32, w: 1.7, h: 0.28, fontSize: 10, color: "A9B1C2", align: "center", valign: "middle" });

    // side captions
    tx(s, [
      { text: "3 + 3, 그러나 5명", options: { bold: true, color: INK, fontSize: 16, breakLine: true } },
      { text: "자문 3인과 실행 3인이 한 사람을 공유합니다. 전략을 세운 사람이 실행에서 빠지지 않는 구조입니다.", options: { color: MUTE, fontSize: 12 } },
    ], { x: 10.15, y: 3.0, w: 2.58, h: 1.9, valign: "top", paraSpaceAfter: 8 });
    tx(s, [
      { text: "읽는 법", options: { bold: true, color: INK, fontSize: 16, breakLine: true } },
      { text: "원은 역할, 겹친 영역은 두 역할을 함께 맡는 인력입니다.", options: { color: MUTE, fontSize: 12 } },
    ], { x: 0.6, y: 3.0, w: 1.65, h: 1.9, valign: "top", paraSpaceAfter: 8 });

    s.addNotes("조직도 B(교집합형). 계층 구조 대신 역할의 겹침을 보여주는 버전입니다. 제안서·피칭에서 '시니어는 영업, 실행은 주니어'라는 클라이언트의 흔한 우려에 구조로 답하는 장표입니다. A/B 중 한 장만 사용하세요.");
  }

  // ════════════════════════════════════════════════════
  // Slide 3 — 팀 소개 (5인 카드 + 겹치는 그룹 브래킷)
  // ════════════════════════════════════════════════════
  pres.addSection({ title: "팀 소개" });
  {
    const s = pres.addSlide({ masterName: "TITLE_ONLY", sectionTitle: "팀 소개" });
    header(s, "TEAM", "전략가와 실행가로 구성된 5인 전담팀");

    const people = [
      { n: "윤용로", g: "adv" }, { n: "박수진", g: "adv" }, { n: "강나형", g: "both" },
      { n: "박혜미", g: "exe" }, { n: "손영은", g: "exe" },
    ];
    const x0 = 0.6, gap = 0.22, cw = (12.13 - gap * 4) / 5, cy = 2.55, ch = 4.15;
    const colX = (i) => x0 + i * (cw + gap);

    // group brackets (overlap on card 3)
    const bracket = (i0, i1, y, color, text, align) => {
      const x = colX(i0), w = colX(i1) + cw - x;
      s.addShape(pres.shapes.LINE, { x, y: y + 0.42, w, h: 0, line: { color, width: 2.25 } });
      s.addShape(pres.shapes.LINE, { x, y: y + 0.42, w: 0, h: 0.16, line: { color, width: 2.25 } });
      s.addShape(pres.shapes.LINE, { x: x + w, y: y + 0.42, w: 0, h: 0.16, line: { color, width: 2.25 } });
      tx(s, text, { x, y, w, h: 0.34, fontSize: 13, bold: true, color, align, valign: "bottom" });
    };
    bracket(0, 2, 1.65, ADV, "전략 자문  STRATEGIC ADVISORY", "left");
    bracket(2, 4, 1.98, EXE, "실행  EXECUTION", "right");

    people.forEach((p, i) => {
      const x = colX(i), dark = p.g === "both";
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: cy, w: cw, h: ch, rectRadius: 0.08,
        fill: { color: dark ? INK : WHITE }, line: { color: dark ? INK : LINE, width: 0.75 },
        objectName: `team-card-${i + 1}`,
        shadow: { type: "outer", color: "000000", opacity: dark ? 0.2 : 0.07, blur: 8, offset: 2, angle: 90 } });
      // photo
      const pd = 1.05;
      s.addShape(pres.shapes.OVAL, { x: x + 0.25, y: cy + 0.3, w: pd, h: pd, fill: { color: dark ? "2A3142" : BG2 },
        line: { color: dark ? "4A5368" : LINE, width: 0.75 }, objectName: `team-photo-${i + 1}` });
      s.addImage({ data: dark ? IC.userW : IC.user, x: x + 0.25 + 0.27, y: cy + 0.3 + 0.27, w: 0.5, h: 0.5, altText: "사진 자리" });
      // group chip
      const chip = p.g === "adv" ? [["자문", ADV]] : p.g === "exe" ? [["실행", EXE]] : [["자문", ADV], ["실행", EXE]];
      chip.forEach(([t, c], k) => {
        const chW = 0.62, chX = x + cw - 0.25 - chW, chY = cy + 0.3 + k * 0.38;
        s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: chX, y: chY, w: chW, h: 0.3, rectRadius: 0.15,
          fill: { color: c }, line: dark && c === ADV ? { color: "8090B0", width: 0.75 } : { type: "none" } });
        tx(s, t, { x: chX, y: chY, w: chW, h: 0.3, fontSize: 10, bold: true, color: WHITE, align: "center", valign: "middle" });
      });
      tx(s, p.n, { x: x + 0.25, y: cy + 1.55, w: cw - 0.5, h: 0.48, fontSize: 22, bold: true, color: dark ? WHITE : INK });
      tx(s, "[직함 / 소속]", { x: x + 0.25, y: cy + 2.03, w: cw - 0.5, h: 0.3, fontSize: 11, bold: true, color: dark ? "FFB49E" : (p.g === "exe" ? EXE : ADV) });
      s.addShape(pres.shapes.LINE, { x: x + 0.25, y: cy + 2.5, w: cw - 0.5, h: 0, line: { color: dark ? "3A4256" : LINE, width: 0.75 } });
      tx(s, [
        { text: "[주요 경력]", options: { bullet: true, breakLine: true } },
        { text: "[전문 분야]", options: { bullet: true, breakLine: true } },
        { text: "[대표 프로젝트]", options: { bullet: true } },
      ], { x: x + 0.25, y: cy + 2.65, w: cw - 0.5, h: 1.25, fontSize: 12, color: dark ? "C9CFDB" : MUTE,
        paraSpaceAfter: 6, valign: "top" });
    });

    s.addNotes("팀 소개. 상단 브래킷 두 개가 강나형 카드에서 겹치도록 설계해, 조직도의 '교집합' 모티프를 이어갑니다. 대괄호 항목은 실제 경력으로 교체하세요. 경력은 '기관명 + 직책 + 기간' 또는 '정량 성과' 형식으로 맞추면 카드 간 밀도가 균일해집니다.");
  }

  // ════════════════════════════════════════════════════
  // Slide 4 — 운영 방식 (자문 → 실행 → 보정)
  // ════════════════════════════════════════════════════
  {
    const s = pres.addSlide({ masterName: "TITLE_ONLY", sectionTitle: "팀 소개" });
    header(s, "HOW WE WORK", "자문이 실행으로 이어지는 운영 방식");

    const steps = [
      { no: "01", t: "진단 · 전략 설계", who: "전략 자문 그룹", m: "윤용로 · 박수진 · 강나형", d: "환경·이해관계자 분석\n핵심 메시지와 리스크 시나리오 설정", c: ADV, ic: IC.advW, tint: ADV_T },
      { no: "02", t: "실행 · 운영", who: "실행 그룹", m: "강나형 · 박혜미 · 손영은", d: "채널·콘텐츠·미디어 실행\n일정·이슈 대응 운영", c: EXE, ic: IC.exeW, tint: EXE_T },
      { no: "03", t: "성과 점검 · 전략 보정", who: "전 구성원", m: "5인 공동", d: "성과 지표 리뷰\n자문 그룹의 전략 재조정", c: INK, ic: IC.loopW, tint: BG2 },
    ];
    const x0 = 0.6, gap = 0.55, w = (12.13 - gap * 2) / 3, y = 1.95, h = 3.2;
    steps.forEach((st, i) => {
      const x = x0 + i * (w + gap);
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.1, fill: { color: st.tint },
        line: { type: "none" }, objectName: `step-${st.no}` });
      s.addShape(pres.shapes.OVAL, { x: x + 0.35, y: y + 0.35, w: 0.62, h: 0.62, fill: { color: st.c }, line: { type: "none" } });
      s.addImage({ data: st.ic, x: x + 0.5, y: y + 0.5, w: 0.32, h: 0.32, altText: st.t });
      tx(s, st.no, { x: x + w - 1.2, y: y + 0.3, w: 0.85, h: 0.6, fontSize: 28, bold: true, color: st.c, align: "right" });
      tx(s, st.t, { x: x + 0.35, y: y + 1.15, w: w - 0.7, h: 0.45, fontSize: 19, bold: true, color: INK });
      tx(s, [
        { text: st.who, options: { bold: true, color: st.c, breakLine: true } },
        { text: st.m, options: { color: MUTE } },
      ], { x: x + 0.35, y: y + 1.62, w: w - 0.7, h: 0.6, fontSize: 12, paraSpaceAfter: 2 });
      tx(s, st.d, { x: x + 0.35, y: y + 2.3, w: w - 0.7, h: 0.75, fontSize: 12, color: INK, lineSpacingMultiple: 1.2 });
      if (i < 2) {
        s.addShape(pres.shapes.ISOSCELES_TRIANGLE,
          { x: x + w + 0.15, y: y + h / 2 - 0.16, w: 0.25, h: 0.32, rotate: 90, fill: { color: "B3B9C5" }, line: { type: "none" } });
      }
    });

    // bottom key message
    const ky = 5.5;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: ky, w: 12.13, h: 1.05, rectRadius: 0.1, fill: { color: INK },
      line: { type: "none" }, objectName: "key-message" });
    s.addShape(pres.shapes.OVAL, { x: 0.95, y: ky + 0.25, w: 0.55, h: 0.55, fill: { color: EXE }, line: { type: "none" } });
    s.addImage({ data: IC.linkW, x: 1.08, y: ky + 0.38, w: 0.29, h: 0.29, altText: "연결" });
    tx(s, [
      { text: "No Hand-off  ", options: { bold: true, color: "FFB49E" } },
      { text: "강나형이 01~03 전 단계에 참여해, 자문 단계의 판단이 실행 단계로 손실 없이 전달됩니다.", options: { color: WHITE } },
    ], { x: 1.75, y: ky, w: 10.7, h: 1.05, fontSize: 15, valign: "middle" });

    s.addNotes("운영 방식. 01~03 단계별 담당 그룹을 명시하고, 강나형이 모든 단계에 걸쳐 있다는 점을 하단 메시지로 정리했습니다. 단계별 세부 업무(설명 2줄)는 실제 제안 과업에 맞게 수정하세요.");
  }

  // ════════════════════════════════════════════════════
  // 업무 관리 A안 — 사이클형 (이해 → 발굴 → 제안 → 실행) + 월간 미팅 + 협업
  // ════════════════════════════════════════════════════
  pres.addSection({ title: "업무 관리" });
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "업무 관리" });
    tx(s, "업무 관리", { x: 0.6, y: 0.5, w: 4, h: 0.3, fontSize: 12, bold: true, color: EXE });
    tx(s, "Brief를 기다리지 않고, 먼저 제안합니다", { x: 0.6, y: 0.82, w: 12.1, h: 0.6, fontSize: 28, bold: true, color: INK });
    tx(s, "한국마즈의 Business · Corporate Affairs 목표에서 출발해, 스토리와 기회를 선제적으로 발굴합니다",
      { x: 0.6, y: 1.45, w: 12.1, h: 0.35, fontSize: 14, color: MUTE });

    const steps = [
      { no: "01", en: "Understand", k: "이해", d: "한국마즈의 Business · CA 목표와\n우선순위를 함께 정렬" },
      { no: "02", en: "Discover", k: "발굴", d: "미디어 · 소비자 트렌드 상시 파악\n주요 미디어와 장기적 관계 구축" },
      { no: "03", en: "Propose", k: "제안", d: "새로운 커뮤니케이션 기회와\n플랜을 선제적으로 제안" },
      { no: "04", en: "Execute", k: "실행", d: "기획부터 실행까지 직접 수행\n성과로 증명" },
    ];
    const x0 = 0.6, gap = 0.3, cw = (12.13 - gap * 3) / 4, y = 2.1;
    const colX = (i) => x0 + i * (cw + gap);
    steps.forEach((st, i) => {
      const x = colX(i);
      s.addShape(pres.shapes.LINE, { x, y, w: cw, h: 0, line: { color: INK, width: 1.25 } });
      tx(s, [
        { text: st.no + "  ", options: { color: EXE, bold: true } },
        { text: st.en, options: { color: MUTE } },
      ], { x, y: y + 0.15, w: cw, h: 0.3, fontSize: 12 });
      tx(s, st.k, { x, y: y + 0.5, w: cw, h: 0.5, fontSize: 22, bold: true, color: INK });
      tx(s, st.d, { x, y: y + 1.05, w: cw, h: 0.62, fontSize: 12, color: INK, lineSpacingMultiple: 1.15, valign: "top" });
      if (i < 3) tx(s, "→", { x: x + cw, y: y + 0.5, w: gap, h: 0.5, fontSize: 16, color: "B3B9C5", align: "center", valign: "middle" });
    });

    // role brackets: advisory 01–03, execution 02–04 (overlap = 강나형)
    const bracket = (i0, i1, by, color, label, names, align) => {
      const x = colX(i0), w = colX(i1) + cw - x;
      s.addShape(pres.shapes.LINE, { x, y: by, w, h: 0, line: { color, width: 2.25 } });
      s.addShape(pres.shapes.LINE, { x, y: by - 0.12, w: 0, h: 0.12, line: { color, width: 2.25 } });
      s.addShape(pres.shapes.LINE, { x: x + w, y: by - 0.12, w: 0, h: 0.12, line: { color, width: 2.25 } });
      tx(s, [
        { text: label + "   ", options: { bold: true, color } },
        { text: names, options: { color: INK } },
      ], { x, y: by + 0.06, w, h: 0.3, fontSize: 11, align });
    };
    bracket(0, 2, 4.0, ADV, "전략 자문", "윤용로 · 박수진 · 강나형", "left");
    bracket(1, 3, 4.5, EXE, "실행", "강나형 · 박혜미 · 손영은", "right");

    // Monthly meeting
    const by = 5.15, bh = 1.75, mw = 7.75;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: by, w: mw, h: bh, fill: { color: BG2 }, line: { type: "none" }, objectName: "monthly" });
    tx(s, [
      { text: "월간 미팅", options: { bold: true, color: INK, fontSize: 16 } },
      { text: "    매월 정기 보고 · 자문 그룹과 실행 그룹 함께 참석", options: { color: MUTE, fontSize: 11 } },
    ], { x: 0.9, y: by + 0.2, w: mw - 0.6, h: 0.35, valign: "middle" });
    const ag = [
      ["전월 성과 리뷰", "정량 · 정성 실적\n미디어 반응 분석"],
      ["트렌드 인사이트", "미디어 · 소비자 동향\n기회 요인 도출"],
      ["신규 기회 제안", "스토리 · 캠페인\n아이디어 제안"],
      ["차월 계획 확정", "우선순위 · 일정\n공동 합의"],
    ];
    const aw = (mw - 0.6 - 0.2 * 3) / 4;
    ag.forEach(([t, d], i) => {
      const x = 0.9 + i * (aw + 0.2);
      s.addShape(pres.shapes.LINE, { x, y: by + 0.72, w: aw, h: 0, line: { color: "C3C8D1", width: 0.75 } });
      tx(s, [
        { text: `0${i + 1} `, options: { color: EXE, bold: true } },
        { text: t, options: { color: INK, bold: true } },
      ], { x, y: by + 0.82, w: aw, h: 0.3, fontSize: 12 });
      tx(s, d, { x, y: by + 1.15, w: aw, h: 0.5, fontSize: 11, color: MUTE, lineSpacingMultiple: 1.1, valign: "top" });
    });

    // Collaboration
    const cx = 0.6 + mw + 0.3, cwid = 12.73 - cx;
    s.addShape(pres.shapes.RECTANGLE, { x: cx, y: by, w: cwid, h: bh, fill: { color: INK }, line: { type: "none" }, objectName: "collab" });
    tx(s, "협업 방식", { x: cx + 0.3, y: by + 0.2, w: cwid - 0.6, h: 0.35, fontSize: 16, bold: true, color: WHITE, valign: "middle" });
    tx(s, [
      { text: "상시 소통  ", options: { bold: true, color: "FFB49E" } },
      { text: "이슈 발생 시 즉시 공유", options: { color: WHITE, breakLine: true } },
      { text: "공동 기획  ", options: { bold: true, color: "FFB49E" } },
      { text: "기획 초기 단계부터 함께 참여", options: { color: WHITE, breakLine: true } },
      { text: "즉시 반영  ", options: { bold: true, color: "FFB49E" } },
      { text: "미팅 결과를 다음 실행에 반영", options: { color: WHITE } },
    ], { x: cx + 0.3, y: by + 0.7, w: cwid - 0.5, h: 0.95, fontSize: 12, paraSpaceAfter: 5, valign: "top" });

    s.addNotes("업무 관리 A안(사이클형). 01 이해 → 02 발굴 → 03 제안 → 04 실행의 흐름 아래에 전략 자문(01~03)과 실행(02~04) 담당을 겹쳐 표시해, 자문과 실무가 연결되는 지점을 보여줍니다. 하단은 월간 미팅 안건과 협업 방식입니다.");
  }

  // ════════════════════════════════════════════════════
  // 업무 관리 B안 — 전환(From→To) + 월간 미팅 + 운영 캘린더
  // ════════════════════════════════════════════════════
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "업무 관리" });
    tx(s, "업무 관리", { x: 0.6, y: 0.5, w: 4, h: 0.3, fontSize: 12, bold: true, color: EXE });
    tx(s, "Brief 실행을 넘어, 한국마즈의 목표에서 출발합니다", { x: 0.6, y: 0.82, w: 12.1, h: 0.6, fontSize: 28, bold: true, color: INK });
    tx(s, "전략 자문과 실무를 하나로 연결해, 제안이 성과로 이어지는 업무 관리 체계",
      { x: 0.6, y: 1.45, w: 12.1, h: 0.35, fontSize: 14, color: MUTE });

    // ── Left: From → To
    const L = 0.6, LW = 5.5, ty = 2.1;
    tx(s, "일반적인 대행", { x: L, y: ty, w: 2.0, h: 0.3, fontSize: 11, bold: true, color: MUTE, valign: "bottom" });
    tx(s, "우리의 방식", { x: L + 2.45, y: ty, w: 3.0, h: 0.3, fontSize: 11, bold: true, color: EXE, valign: "bottom" });
    s.addShape(pres.shapes.LINE, { x: L, y: ty + 0.38, w: LW, h: 0, line: { color: INK, width: 1.25 } });
    const shifts = [
      ["Brief를 받아 실행", "Business · CA 목표에서 기획"],
      ["요청이 오면 대응", "스토리와 기회를 선제적으로 발굴"],
      ["필요할 때 매체 접촉", "주요 미디어와 장기적 관계 구축"],
      ["결과만 보고", "트렌드 인사이트와 새 플랜 제안"],
    ];
    const rh = 0.6;
    shifts.forEach(([f, t], i) => {
      const y = ty + 0.45 + i * rh;
      tx(s, f, { x: L, y, w: 2.0, h: rh, fontSize: 12, color: MUTE, valign: "middle" });
      tx(s, "→", { x: L + 2.0, y, w: 0.4, h: rh, fontSize: 14, color: EXE, align: "center", valign: "middle" });
      tx(s, t, { x: L + 2.45, y, w: LW - 2.45, h: rh, fontSize: 13, bold: true, color: INK, valign: "middle" });
      s.addShape(pres.shapes.LINE, { x: L, y: y + rh, w: LW, h: 0, line: { color: LINE, width: 0.75 } });
    });

    // Left bottom: advisory x execution
    const ly = 5.25, lh = 1.65;
    s.addShape(pres.shapes.RECTANGLE, { x: L, y: ly, w: LW, h: lh, fill: { color: INK }, line: { type: "none" }, objectName: "adv-exe" });
    tx(s, "전략 자문 × 실행", { x: L + 0.3, y: ly + 0.18, w: LW - 0.6, h: 0.35, fontSize: 16, bold: true, color: WHITE });
    tx(s, "자문 그룹이 방향과 리스크를 판단하고, 실행 그룹이 같은 맥락에서 바로 실행합니다.",
      { x: L + 0.3, y: ly + 0.55, w: LW - 0.6, h: 0.5, fontSize: 12, color: "D5D9E2", lineSpacingMultiple: 1.1, valign: "top" });
    tx(s, [
      { text: "전략 자문 ", options: { bold: true, color: "A9B8D6" } },
      { text: "윤용로 · 박수진 · 강나형", options: { color: WHITE } },
      { text: "     실행 ", options: { bold: true, color: "FFB49E" } },
      { text: "강나형 · 박혜미 · 손영은", options: { color: WHITE } },
    ], { x: L + 0.3, y: ly + 1.15, w: LW - 0.5, h: 0.3, fontSize: 11 });

    // ── Right: Monthly meeting + calendar
    const R = 6.55, RW = 12.73 - R;
    tx(s, [
      { text: "월간 미팅", options: { bold: true, color: INK, fontSize: 16 } },
      { text: "   매월 정기 보고", options: { color: MUTE, fontSize: 11 } },
    ], { x: R, y: ty - 0.05, w: RW, h: 0.35, valign: "bottom" });
    s.addShape(pres.shapes.LINE, { x: R, y: ty + 0.38, w: RW, h: 0, line: { color: INK, width: 1.25 } });
    const ag = [
      ["전월 성과 리뷰", "정량 · 정성 실적\n미디어 반응"],
      ["트렌드 인사이트", "미디어 · 소비자\n동향 공유"],
      ["신규 기회 제안", "스토리 · 캠페인\n아이디어"],
      ["차월 계획 확정", "우선순위 · 일정\n공동 합의"],
    ];
    const aw = (RW - 0.2 * 3) / 4;
    ag.forEach(([t, d], i) => {
      const x = R + i * (aw + 0.2);
      tx(s, `0${i + 1}`, { x, y: ty + 0.55, w: aw, h: 0.35, fontSize: 18, bold: true, color: EXE });
      tx(s, t, { x, y: ty + 0.92, w: aw, h: 0.3, fontSize: 12, bold: true, color: INK });
      tx(s, d, { x, y: ty + 1.24, w: aw, h: 0.5, fontSize: 11, color: MUTE, lineSpacingMultiple: 1.1, valign: "top" });
    });

    // calendar M1–M12
    const cy = 4.2, lw = 1.35, mw = (RW - lw) / 12, rH = 0.36;
    for (let m = 0; m < 12; m++) {
      tx(s, `M${m + 1}`, { x: R + lw + m * mw, y: cy, w: mw, h: 0.28, fontSize: 10, color: MUTE, align: "center", valign: "middle" });
    }
    s.addShape(pres.shapes.LINE, { x: R, y: cy + 0.32, w: RW, h: 0, line: { color: LINE, width: 0.75 } });
    const rowsC = [
      { n: "상시 모니터링", type: "bar", c: EXE_T },
      { n: "월간 미팅", type: "dots", c: INK, months: [...Array(12).keys()] },
      { n: "분기 전략 점검", type: "dots", c: ADV, months: [2, 5, 8, 11] },
    ];
    rowsC.forEach((r, i) => {
      const y = cy + 0.42 + i * (rH + 0.08);
      tx(s, r.n, { x: R, y, w: lw, h: rH, fontSize: 11, bold: true, color: INK, valign: "middle" });
      if (r.type === "bar") {
        s.addShape(pres.shapes.RECTANGLE, { x: R + lw + 0.04, y: y + 0.07, w: RW - lw - 0.08, h: rH - 0.14,
          fill: { color: r.c }, line: { type: "none" } });
        tx(s, "미디어 · 소비자 트렌드, 이슈", { x: R + lw + 0.15, y, w: RW - lw - 0.3, h: rH, fontSize: 10, color: EXE, valign: "middle" });
      } else {
        r.months.forEach((m) => {
          s.addShape(pres.shapes.RECTANGLE, { x: R + lw + m * mw + 0.04, y: y + 0.07, w: mw - 0.08, h: rH - 0.14,
            fill: { color: r.c }, line: { type: "none" } });
        });
      }
    });
    tx(s, "* 이슈 발생 시 수시 보고 · 즉시 대응", { x: R, y: cy + 1.75, w: RW, h: 0.28, fontSize: 10, color: MUTE });

    // deliverable
    const dy = 6.35;
    s.addShape(pres.shapes.LINE, { x: R, y: dy - 0.12, w: RW, h: 0, line: { color: LINE, width: 0.75 } });
    tx(s, [
      { text: "월간 보고서  ", options: { bold: true, color: INK } },
      { text: "전월 실적(정량 · 정성) · 미디어 반응 · 트렌드 인사이트 · 차월 계획", options: { color: MUTE } },
    ], { x: R, y: dy, w: RW, h: 0.4, fontSize: 11, valign: "middle" });

    s.addNotes("업무 관리 B안(전환형). 왼쪽은 '일반적인 대행'과 우리 방식의 차이, 오른쪽은 월간 미팅 안건과 12개월 운영 리듬입니다. 계약 시작 월을 알 수 없어 M1~M12로 표기했으며, 분기 전략 점검은 제안 항목입니다.");
  }

  // ════════════════════════════════════════════════════
  // 리스크 관리 — 3안 (Mars 블루 템플릿 톤, 선 최소화)
  // ════════════════════════════════════════════════════
  pres.addSection({ title: "리스크 관리" });
  const RB = { blue: "0000A0", mid: "3535C4", lite: "6E6EDB", tint: "ECEEFC", mint: "1CCFC0", yel: "F6C744", ink: "1B1B3A", mute: "5B5F7A", soft: "C5CAF5" };
  const fa6 = require("react-icons/fa6");
  const ric = async (name, hex) => icon(fa6[name], hex);
  const RI = {};
  for (const [k, n] of [["eye", "FaEye"], ["bolt", "FaBolt"], ["news", "FaNewspaper"], ["search", "FaMagnifyingGlass"],
    ["clip", "FaClipboardList"], ["horn", "FaBullhorn"], ["warn", "FaTriangleExclamation"]]) {
    RI[k] = await ric(n, "FFFFFF"); RI[k + "B"] = await ric(n, RB.blue);
  }
  const REQ = [
    { ic: "eye", t: "빠른 인지", d: "이슈를 얼마나 빨리 인지하는가" },
    { ic: "bolt", t: "신속한 보고 · 대응", d: "다양한 경험을 토대로 신속한 보고 · 공유,\n빠른 대응체계 가동" },
    { ic: "news", t: "미디어 네트워크", d: "강력한 미디어 네트워크로\n우호적 메시지의 후속 기사 진행" },
  ];
  const STEPS = [
    { ic: "eye", t: "상시 모니터링 · 위기 감지", d: "미디어 · SNS 부정 이슈 직접 노출\n회사 내 · 외부 부정 이슈 경고" },
    { ic: "search", t: "상황 분석", d: "담당자 신속 보고 · PR팀 협력 강화\n사안에 따라 위기대응 T/F 구성" },
    { ic: "clip", t: "대응방안 수립", d: "대응 문구 협의\n콘텐츠 · 채널 전략 수립" },
    { ic: "horn", t: "공식 대응 · 사후관리", d: "모니터링 · 피드백 · 리포트" },
  ];
  const PRIN = ["타이밍", "진정성", "명확성", "책임감", "지속성"];
  const PURPOSE = "기업 · 브랜드의 명성과 평판, 매출에 미칠 영향을 최소화";
  const rHead = (s, title) => {
    tx(s, "리스크 관리", { x: 0.6, y: 0.5, w: 4, h: 0.3, fontSize: 12, bold: true, color: RB.blue });
    tx(s, title, { x: 0.6, y: 0.82, w: 12.1, h: 0.6, fontSize: 26, bold: true, color: RB.ink });
  };
  const shadow = () => ({ type: "outer", color: "000000", opacity: 0.1, blur: 10, offset: 3, angle: 90 });

  // ── 1안: 순환형 (3대 요건 + CRISIS 루프)
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "리스크 관리" });
    rHead(s, "이슈 발생 시, HSMC는 원칙대로 움직입니다");
    tx(s, [{ text: "목적  ", options: { bold: true, color: RB.blue } }, { text: PURPOSE, options: { color: RB.mute } }],
      { x: 0.6, y: 1.45, w: 12.1, h: 0.35, fontSize: 14 });

    // left: requirements
    tx(s, "리스크 관리 3대 필수 요건", { x: 0.6, y: 2.0, w: 4.6, h: 0.32, fontSize: 13, bold: true, color: RB.blue });
    REQ.forEach((r, i) => {
      const y = 2.45 + i * 1.2;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y, w: 4.6, h: 1.05, rectRadius: 0.12, fill: { color: RB.tint }, line: { type: "none" } });
      s.addShape(pres.shapes.OVAL, { x: 0.8, y: y + 0.24, w: 0.58, h: 0.58, fill: { color: RB.blue }, line: { type: "none" } });
      s.addImage({ data: RI[r.ic], x: 0.94, y: y + 0.38, w: 0.3, h: 0.3, altText: r.t });
      tx(s, r.t, { x: 1.55, y: y + 0.14, w: 3.5, h: 0.34, fontSize: 15, bold: true, color: RB.ink });
      tx(s, r.d, { x: 1.55, y: y + 0.48, w: 3.55, h: 0.5, fontSize: 10.5, color: RB.mute, valign: "top", lineSpacingMultiple: 1.05 });
    });

    // right: loop
    const cx = 9.17, cy = 4.15, ring = 2.6, core = 1.75;
    s.addShape(pres.shapes.OVAL, { x: cx - ring / 2, y: cy - ring / 2, w: ring, h: ring, fill: { color: "FFFFFF" },
      line: { color: RB.mint, width: 3, dashType: "dash" }, objectName: "loop-ring" });
    s.addShape(pres.shapes.OVAL, { x: cx - core / 2, y: cy - core / 2, w: core, h: core, fill: { color: RB.blue }, line: { type: "none" }, objectName: "crisis" });
    s.addImage({ data: await ric("FaTriangleExclamation", RB.yel), x: cx - 0.17, y: cy - 0.68, w: 0.34, h: 0.3, altText: "위기" });
    tx(s, [
      { text: "CRISIS", options: { fontSize: 18, bold: true, color: "FFFFFF", breakLine: true } },
      { text: "고객 불만 감지\n부정기사 확산", options: { fontSize: 10, color: RB.soft } },
    ], { x: cx - core / 2, y: cy - 0.38, w: core, h: 1.0, align: "center", valign: "top" });

    const cw = 2.75, ch = 1.15, pos = [[5.6, 2.0], [12.73 - cw, 2.0], [12.73 - cw, 6.3 - ch], [5.6, 6.3 - ch]];
    const dots = [[-1, -1], [1, -1], [1, 1], [-1, 1]];
    STEPS.forEach((st, i) => {
      const [x, y] = pos[i];
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: cw, h: ch, rectRadius: 0.1, fill: { color: "FFFFFF" },
        line: { type: "none" }, shadow: shadow(), objectName: `loop-step-${i + 1}` });
      tx(s, st.t, { x: x + 0.2, y: y + 0.14, w: cw - 0.35, h: 0.32, fontSize: 13, bold: true, color: RB.blue });
      tx(s, st.d, { x: x + 0.2, y: y + 0.48, w: cw - 0.3, h: 0.6, fontSize: 10, color: RB.ink, valign: "top", lineSpacingMultiple: 1.05 });
      const off = (ring / 2) * 0.7071, [dx, dy] = dots[i];
      s.addShape(pres.shapes.OVAL, { x: cx + dx * off - 0.22, y: cy + dy * off - 0.22, w: 0.44, h: 0.44,
        fill: { color: RB.mint }, line: { color: "FFFFFF", width: 2 } });
      tx(s, String(i + 1), { x: cx + dx * off - 0.22, y: cy + dy * off - 0.22, w: 0.44, h: 0.44, fontSize: 13, bold: true,
        color: RB.blue, align: "center", valign: "middle" });
    });

    // principles
    tx(s, "5대 원칙", { x: 0.6, y: 6.5, w: 1.3, h: 0.45, fontSize: 13, bold: true, color: RB.blue, valign: "middle" });
    PRIN.forEach((p, i) => {
      const x = 1.95 + i * 2.17;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 6.5, w: 2.0, h: 0.45, rectRadius: 0.225, fill: { color: RB.blue }, line: { type: "none" } });
      tx(s, p + "!", { x, y: 6.5, w: 2.0, h: 0.45, fontSize: 14, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    });
    s.addNotes("리스크 관리 1안(순환형). 왼쪽은 리스크 관리 3대 필수 요건, 오른쪽은 CRISIS를 중심으로 ① 감지 → ② 분석 → ③ 수립 → ④ 대응 · 사후관리가 시계 방향으로 도는 구조입니다. 사후관리가 다시 모니터링으로 이어진다는 의미를 담았습니다.");
  }

  // ── 2안: 쉐브론 프로세스형
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "리스크 관리" });
    rHead(s, "빠르게 알고, 바르게 대응합니다");

    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.6, w: 12.13, h: 0.8, rectRadius: 0.1, fill: { color: RB.blue }, line: { type: "none" }, objectName: "purpose" });
    tx(s, [
      { text: "리스크 관리의 목적     ", options: { bold: true, color: RB.mint, fontSize: 13 } },
      { text: PURPOSE + "합니다", options: { bold: true, color: "FFFFFF", fontSize: 18 } },
    ], { x: 0.9, y: 1.6, w: 11.6, h: 0.8, valign: "middle" });

    const tw = (12.13 - 0.5) / 3;
    REQ.forEach((r, i) => {
      const x = 0.6 + i * (tw + 0.25), y = 2.65;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: tw, h: 1.45, rectRadius: 0.1, fill: { color: RB.tint }, line: { type: "none" } });
      tx(s, `0${i + 1}`, { x: x + 0.25, y: y + 0.2, w: 0.8, h: 0.5, fontSize: 26, bold: true, color: RB.mint });
      s.addImage({ data: RI[r.ic + "B"], x: x + tw - 0.6, y: y + 0.25, w: 0.34, h: 0.34, altText: r.t });
      tx(s, r.t, { x: x + 0.25, y: y + 0.68, w: tw - 0.5, h: 0.3, fontSize: 15, bold: true, color: RB.ink });
      tx(s, r.d.replace("\n", " "), { x: x + 0.25, y: y + 0.98, w: tw - 0.4, h: 0.42, fontSize: 10, color: RB.mute, valign: "top" });
    });

    // process
    const py = 4.35, ph = 0.95;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: py, w: 1.95, h: ph, rectRadius: 0.1, fill: { color: RB.yel }, line: { type: "none" }, objectName: "crisis-B" });
    tx(s, [
      { text: "CRISIS", options: { bold: true, color: RB.blue, fontSize: 16, breakLine: true } },
      { text: "고객 불만 감지 · 부정기사 확산", options: { color: RB.blue, fontSize: 9 } },
    ], { x: 0.65, y: py, w: 1.85, h: ph, align: "center", valign: "middle" });
    const fills = [RB.blue, RB.mid, RB.lite, RB.mint];
    const chw = 2.68, x0 = 2.55;
    STEPS.forEach((st, i) => {
      const x = x0 + i * (chw - 0.2);
      s.addShape(pres.shapes.CHEVRON, { x, y: py, w: chw, h: ph, fill: { color: fills[i] }, line: { type: "none" }, objectName: `chev-${i + 1}` });
      tx(s, st.t, { x: x + 0.5, y: py, w: chw - 0.9, h: ph, fontSize: 12, bold: true, color: i === 3 ? RB.blue : "FFFFFF", align: "center", valign: "middle" });
      tx(s, st.d, { x: x + 0.3, y: py + ph + 0.15, w: chw - 0.4, h: 0.6, fontSize: 10, color: RB.ink, align: "center", valign: "top", lineSpacingMultiple: 1.05 });
    });

    tx(s, PRIN.flatMap((p, i) => [{ text: p, options: { color: RB.blue } }, { text: i < 4 ? "!   " : "!", options: { color: RB.mint } }]),
      { x: 0.6, y: 6.3, w: 12.13, h: 0.6, fontSize: 24, bold: true, align: "center", valign: "middle", objectName: "principles" });
    s.addNotes("리스크 관리 2안(프로세스형). 위에 목적, 가운데 3대 필수 요건, 아래 CRISIS에서 출발하는 4단계 대응 흐름, 맨 아래 5대 원칙입니다. 참고 장표의 구성(위기 → 단계 → 원칙)을 가로 흐름으로 재구성했습니다.");
  }

  // ── 3안: 블루 분할형
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "리스크 관리" });
    const LW = 5.1;
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: LW, h: 7.5, fill: { color: RB.blue }, line: { type: "none" }, objectName: "panel" });
    tx(s, "RISK MANAGEMENT", { x: 0.6, y: 0.5, w: 4, h: 0.3, fontSize: 12, bold: true, color: RB.mint, charSpacing: 2 });
    tx(s, "이슈 발생 시,\nHSMC의 기본 원칙", { x: 0.6, y: 0.85, w: 4.3, h: 1.2, fontSize: 28, bold: true, color: "FFFFFF", valign: "top", lineSpacingMultiple: 1.05 });
    tx(s, PURPOSE + "하는 것이 리스크 관리의 목적입니다.", { x: 0.6, y: 2.15, w: 4.1, h: 0.7, fontSize: 12, color: RB.soft, valign: "top", lineSpacingMultiple: 1.15 });
    REQ.forEach((r, i) => {
      const y = 3.15 + i * 1.15;
      tx(s, `0${i + 1}`, { x: 0.6, y, w: 0.8, h: 0.5, fontSize: 26, bold: true, color: RB.mint });
      tx(s, r.t, { x: 1.45, y: y + 0.02, w: 3.3, h: 0.36, fontSize: 16, bold: true, color: "FFFFFF" });
      tx(s, r.d, { x: 1.45, y: y + 0.4, w: 3.4, h: 0.6, fontSize: 10.5, color: RB.soft, valign: "top", lineSpacingMultiple: 1.05 });
    });

    // right: stepper
    const RX = LW + 0.6, RW = 12.73 - RX;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: RX, y: 0.55, w: RW, h: 0.6, rectRadius: 0.3, fill: { color: RB.yel }, line: { type: "none" }, objectName: "crisis-C" });
    s.addImage({ data: RI.warnB, x: RX + 0.25, y: 0.69, w: 0.34, h: 0.3, altText: "위기" });
    tx(s, [{ text: "CRISIS   ", options: { bold: true } }, { text: "고객 불만 감지 · 부정기사 확산" }],
      { x: RX + 0.75, y: 0.55, w: RW - 1, h: 0.6, fontSize: 14, color: RB.blue, valign: "middle" });
    s.addShape(pres.shapes.RECTANGLE, { x: RX + 0.37, y: 1.5, w: 0.06, h: 3.2, fill: { color: RB.tint }, line: { type: "none" } });
    STEPS.forEach((st, i) => {
      const y = 1.42 + i * 1.0;
      s.addShape(pres.shapes.OVAL, { x: RX + 0.05, y, w: 0.7, h: 0.7, fill: { color: i === 3 ? RB.mint : RB.blue }, line: { color: "FFFFFF", width: 3 } });
      s.addImage({ data: i === 3 ? RI[st.ic + "B"] : RI[st.ic], x: RX + 0.25, y: y + 0.2, w: 0.3, h: 0.3, altText: st.t });
      tx(s, [{ text: `STEP ${i + 1}  `, options: { color: RB.mint, bold: true, fontSize: 11 } }, { text: st.t, options: { color: RB.ink, bold: true, fontSize: 16 } }],
        { x: RX + 1.0, y: y - 0.02, w: RW - 1.0, h: 0.38, valign: "middle" });
      tx(s, st.d.replace("\n", "  ·  "), { x: RX + 1.0, y: y + 0.38, w: RW - 1.0, h: 0.32, fontSize: 11, color: RB.mute, valign: "top" });
    });

    // principles as circles
    const pd = 0.98, pg = (RW - pd * 5) / 4, py = 5.85;
    PRIN.forEach((p, i) => {
      const x = RX + i * (pd + pg);
      s.addShape(pres.shapes.OVAL, { x, y: py, w: pd, h: pd, fill: { color: i % 2 ? RB.tint : RB.blue }, line: { type: "none" } });
      tx(s, p, { x, y: py, w: pd, h: pd, fontSize: 13, bold: true, color: i % 2 ? RB.blue : "FFFFFF", align: "center", valign: "middle" });
    });
    tx(s, "5대 원칙", { x: RX, y: py - 0.42, w: 3, h: 0.3, fontSize: 12, bold: true, color: RB.blue });
    s.addNotes("리스크 관리 3안(블루 분할형). 왼쪽 블루 패널에 목적과 3대 필수 요건, 오른쪽에 CRISIS → STEP 1~4 세로 흐름과 5대 원칙을 원형으로 배치했습니다. 템플릿의 Mars 블루를 가장 강하게 쓰는 안입니다.");
  }

  // ════════════════════════════════════════════════════
  // 사안별 프로세스 매뉴얼화 — 3안
  // ════════════════════════════════════════════════════
  const SEV = [
    { n: "심각", c: "C8102E", t: "FFFFFF", items: ["법적 응대가 필요한 경우", "질문 · 댓글이 소비자 정서에 반감을 사거나 법적 이슈가 있는 경우", "제품 · 서비스에 대한 심각한 부정적 사실을 다루는 경우"] },
    { n: "주시 필요", c: "F2B705", t: RB.ink, items: ["담당자의 응대안 확인이 필요한 경우", "이슈 상황은 아니나 객관적 · 부정적 사실을 다루는 경우"] },
    { n: "일반", c: "7A8599", t: "FFFFFF", items: ["긍정 · 부정과 무관한 단순 정보 문의 등 자연스럽게 응대할 수 있는 경우"] },
  ];
  const STG = [
    { no: "0", ko: "즉각 보고", en: "Threat Identified", c: "C8102E", t: "FFFFFF", d: "긴급 뉴스 인지 즉시 한국마즈 담당자에게 알림 · 보고" },
    { no: "1", ko: "확대 보고 · 이슈 진단", en: "Escalation", c: "F2B705", t: RB.ink, d: "한국마즈 담당자에게 연락, 1차 피드백을 해당 채널에 게재 · 온라인 채널 내 이슈 진단" },
    { no: "1-2", ko: "실행안 논의", en: "Stakeholder Discussion", c: "8A8F99", t: "FFFFFF", d: "한국마즈 담당자가 위기관리 TF와 위험 수준 결론 · 실행안 논의, HSMC는 위기 발생 후 48시간 집중 실시간 모니터링" },
    { no: "2-3", ko: "대응 실행", en: "Action Taken", c: "3A3F4B", t: "FFFFFF", d: "HSMC가 작성한 초기 대응 입장문 · Q&A로 1차 공식 대응, 비상 대책안 실행" },
    { no: "3+", ko: "모니터링 · 팔로업", en: "Follow-up", c: "16161D", t: "FFFFFF", d: "HSMC 모니터링 지속, 한국마즈 담당자와 위기관리 TF의 사후 대책 마련" },
  ];
  const KIT = [["FaFileLines", "홀딩 스테이트먼트"], ["FaCircleQuestion", "예상 Q&A"], ["FaUserTie", "대변인 지정"], ["FaAddressBook", "이해관계자 연락망"], ["FaNewspaper", "미디어 리스트"]];
  const KI = {}, KIB = {};
  for (const [n] of KIT) { KI[n] = await ric(n, "FFFFFF"); KIB[n] = await ric(n, RB.blue); }
  const COMMIT = [
    ["FaBell", "긴급 뉴스 즉시 알림", "Mars Korea · 글로벌 Mars · 브랜드 관련"],
    ["FaClock", "48시간 집중 실시간 모니터링", "위기 발생 후"],
    ["FaFilePen", "초기 대응 입장문 · Q&A 작성", "1차 공식 대응 지원"],
  ];
  const CI = {}, CIB = {};
  for (const [n] of COMMIT) { CI[n] = await ric(n, "FFFFFF"); CIB[n] = await ric(n, RB.blue); }
  const SUB1 = "체계적인 위기관리 프로세스와 한국마즈 담당자와의 긴밀한 협의로, 이슈를 신속하게 파악하고 대응합니다";
  const commitRow = (s, y) => {
    tx(s, "HSMC 대응 약속", { x: 0.6, y, w: 1.55, h: 0.55, fontSize: 12, bold: true, color: RB.blue, valign: "middle" });
    const x0 = 2.2, w = (12.73 - x0 - 0.24) / 3;
    COMMIT.forEach(([ic, t, d], i) => {
      const x = x0 + i * (w + 0.12);
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 0.55, rectRadius: 0.1, fill: { color: RB.mint }, line: { type: "none" }, objectName: `commit-${i + 1}` });
      s.addShape(pres.shapes.OVAL, { x: x + 0.14, y: y + 0.1, w: 0.35, h: 0.35, fill: { color: RB.blue }, line: { type: "none" } });
      s.addImage({ data: CI[ic], x: x + 0.22, y: y + 0.18, w: 0.19, h: 0.19, altText: t });
      tx(s, [{ text: t, options: { bold: true, fontSize: 11, color: RB.blue, breakLine: true } }, { text: d, options: { fontSize: 9, color: RB.ink } }],
        { x: x + 0.6, y, w: w - 0.7, h: 0.55, valign: "middle" });
    });
  };
  const SUBS = [
    "체계적인 위기관리 프로세스로 이슈를 신속하게 파악하고, 사안에 맞게 대응 · 조치합니다",
    "HSMC와 한국마즈 담당자가 긴밀히 협의하며 전략적 컨설팅과 대응 전략을 수립합니다",
  ];
  const mHead = (s, title) => {
    tx(s, "리스크 관리", { x: 0.6, y: 0.45, w: 4, h: 0.3, fontSize: 12, bold: true, color: RB.blue });
    tx(s, title, { x: 0.6, y: 0.75, w: 12.1, h: 0.55, fontSize: 26, bold: true, color: RB.ink });
    tx(s, SUB1, { x: 0.6, y: 1.3, w: 12.1, h: 0.3, fontSize: 12, color: RB.mute, valign: "top" });
    commitRow(s, 1.68);
  };

  // ── 1안: 분류 → 대응 2단계
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "리스크 관리" });
    mHead(s, "사안별 프로세스 매뉴얼화");

    const stepTag = (x, y, k, t) => {
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 0.95, h: 0.32, rectRadius: 0.16, fill: { color: RB.blue }, line: { type: "none" } });
      tx(s, k, { x, y, w: 0.95, h: 0.32, fontSize: 10, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
      tx(s, t, { x: x + 1.05, y, w: 3, h: 0.32, fontSize: 14, bold: true, color: RB.ink, valign: "middle" });
    };
    // A. classify
    const LX = 0.6, LW = 4.35;
    stepTag(LX, 2.33, "STEP 1", "사안 분류");
    const hs = [1.42, 1.05, 0.85];
    let y = 2.75;
    SEV.forEach((v, i) => {
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: LX, y, w: LW, h: hs[i], rectRadius: 0.1, fill: { color: RB.tint }, line: { type: "none" } });
      s.addShape(pres.shapes.OVAL, { x: LX + 0.2, y: y + 0.18, w: 0.32, h: 0.32, fill: { color: v.c }, line: { type: "none" } });
      tx(s, v.n, { x: LX + 0.62, y: y + 0.14, w: 3, h: 0.4, fontSize: 15, bold: true, color: RB.ink, valign: "middle" });
      tx(s, v.items.map((t, k) => ({ text: t, options: { bullet: true, breakLine: k < v.items.length - 1 } })),
        { x: LX + 0.62, y: y + 0.52, w: LW - 0.8, h: hs[i] - 0.6, fontSize: 10, color: RB.mute, valign: "top", paraSpaceAfter: 1 });
      y += hs[i] + 0.12;
    });

    // arrow
    s.addShape(pres.shapes.RIGHT_ARROW, { x: 5.08, y: 4.3, w: 0.42, h: 0.5, fill: { color: RB.mint }, line: { type: "none" } });

    // B. stages
    const RX = 5.65, RW = 12.73 - RX;
    stepTag(RX, 2.33, "STEP 2", "단계별 대응");
    STG.forEach((st, i) => {
      const yy = 2.75 + i * 0.71, h = 0.63;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: RX, y: yy, w: RW, h, rectRadius: 0.08, fill: { color: i % 2 ? "FFFFFF" : RB.tint }, line: { type: "none" } });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: RX + 0.1, y: yy + 0.08, w: 0.75, h: h - 0.16, rectRadius: 0.08, fill: { color: st.c }, line: { type: "none" } });
      tx(s, st.no, { x: RX + 0.1, y: yy + 0.08, w: 0.75, h: h - 0.16, fontSize: 15, bold: true, color: st.t, align: "center", valign: "middle" });
      tx(s, [{ text: st.ko, options: { bold: true, color: RB.ink, fontSize: 12, breakLine: true } }, { text: st.en, options: { color: RB.mute, fontSize: 9 } }],
        { x: RX + 1.0, y: yy, w: 1.9, h, valign: "middle" });
      tx(s, st.d, { x: RX + 2.95, y: yy, w: RW - 3.1, h, fontSize: 10.5, color: RB.ink, valign: "middle", lineSpacingMultiple: 1.05 });
    });

    // toolkit
    const ky = 6.38;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: ky, w: 12.13, h: 0.55, rectRadius: 0.1, fill: { color: RB.blue }, line: { type: "none" }, objectName: "toolkit" });
    tx(s, "사전 준비 키트", { x: 0.85, y: ky, w: 1.6, h: 0.55, fontSize: 12, bold: true, color: RB.mint, valign: "middle" });
    const kw = (12.73 - 2.6 - 0.2) / 5;
    KIT.forEach(([ic, t], i) => {
      const x = 2.6 + i * kw;
      s.addImage({ data: KI[ic], x, y: ky + 0.155, w: 0.24, h: 0.24, altText: t });
      tx(s, t, { x: x + 0.33, y: ky, w: kw - 0.4, h: 0.55, fontSize: 12, bold: true, color: "FFFFFF", valign: "middle" });
    });
    s.addNotes("사안별 프로세스 매뉴얼화 1안(2단계형). STEP 1에서 사안을 심각 · 주시 필요 · 일반으로 분류하고, STEP 2에서 0 → 3+ 단계로 대응합니다. 하단은 사전에 준비해 두는 위기관리 키트 5종입니다.");
  }

  // ── 2안: 심각도 게이지 + 에스컬레이션 계단
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "리스크 관리" });
    mHead(s, "사안별 프로세스 매뉴얼화");

    // gauge (low → high)
    const gy = 2.55, order = [SEV[2], SEV[1], SEV[0]], gw = 12.13 / 3;
    order.forEach((v, i) => {
      const x = 0.6 + i * gw;
      s.addShape(i === 2 ? pres.shapes.PENTAGON : pres.shapes.RECTANGLE, { x, y: gy, w: gw - (i < 2 ? 0.04 : 0), h: 0.42,
        fill: { color: v.c }, line: { type: "none" } });
      tx(s, v.n, { x: x + 0.2, y: gy, w: gw - 0.4, h: 0.42, fontSize: 13, bold: true, color: v.t, valign: "middle" });
      tx(s, v.items.join(" / "), { x: x + 0.2, y: gy + 0.5, w: gw - 0.35, h: 0.65, fontSize: 10, color: RB.mute, valign: "top", lineSpacingMultiple: 1.05 });
    });
    tx(s, "낮음", { x: 0.6, y: gy - 0.27, w: 1, h: 0.25, fontSize: 9, color: RB.mute });
    tx(s, "높음", { x: 11.73, y: gy - 0.27, w: 1, h: 0.25, fontSize: 9, color: RB.mute, align: "right" });

    // staircase
    const base = 6.3, sw = (12.13 - 0.12 * 4) / 5, heights = [1.65, 1.85, 2.05, 2.25, 2.45];
    STG.forEach((st, i) => {
      const x = 0.6 + i * (sw + 0.12), h = heights[i], y = base - h;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: sw, h, rectRadius: 0.08, fill: { color: st.c }, line: { type: "none" }, objectName: `stair-${i + 1}` });
      tx(s, st.no, { x: x + 0.18, y: y + 0.12, w: sw - 0.3, h: 0.5, fontSize: 24, bold: true, color: st.t });
      tx(s, [{ text: st.ko, options: { bold: true, fontSize: 12, breakLine: true } }, { text: st.en, options: { fontSize: 9 } }],
        { x: x + 0.18, y: y + 0.62, w: sw - 0.3, h: 0.5, color: st.t, valign: "top" });
      tx(s, st.d, { x: x + 0.18, y: y + 1.12, w: sw - 0.3, h: h - 1.2, fontSize: 9.5, color: st.t, valign: "top", lineSpacingMultiple: 1.05 });
    });

    // toolkit pills
    const ky = 6.45;
    tx(s, "사전 준비 키트", { x: 0.6, y: ky, w: 1.6, h: 0.42, fontSize: 12, bold: true, color: RB.blue, valign: "middle" });
    const pw = (12.73 - 2.25 - 0.1 * 4) / 5;
    KIT.forEach(([ic, t], i) => {
      const x = 2.25 + i * (pw + 0.1);
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: ky, w: pw, h: 0.42, rectRadius: 0.21, fill: { color: RB.tint }, line: { type: "none" } });
      s.addImage({ data: KIB[ic], x: x + 0.2, y: ky + 0.1, w: 0.22, h: 0.22, altText: t });
      tx(s, t, { x: x + 0.5, y: ky, w: pw - 0.55, h: 0.42, fontSize: 11, bold: true, color: RB.blue, valign: "middle" });
    });
    s.addNotes("사안별 프로세스 매뉴얼화 2안(계단형). 위쪽은 심각도 게이지(일반 → 주시 필요 → 심각), 아래쪽은 0 → 3+ 단계가 계단처럼 올라가며 대응 수위가 높아지는 구조입니다.");
  }

  // ── 3안: 블루 분할 + 타임라인
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "리스크 관리" });
    const LW = 4.2;
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: LW, h: 7.5, fill: { color: RB.blue }, line: { type: "none" }, objectName: "panel" });
    tx(s, "CRISIS MANUAL", { x: 0.6, y: 0.5, w: 3.4, h: 0.3, fontSize: 12, bold: true, color: RB.mint, charSpacing: 2 });
    tx(s, "사안별\n프로세스 매뉴얼화", { x: 0.6, y: 0.85, w: 3.4, h: 1.2, fontSize: 26, bold: true, color: "FFFFFF", valign: "top", lineSpacingMultiple: 1.05 });
    tx(s, SUB1, { x: 0.6, y: 2.12, w: 3.3, h: 0.75, fontSize: 11, color: RB.soft, valign: "top", lineSpacingMultiple: 1.1 });
    tx(s, "HSMC 대응 약속", { x: 0.6, y: 2.98, w: 3.3, h: 0.3, fontSize: 13, bold: true, color: RB.mint });
    COMMIT.forEach(([ic, t, d], i) => {
      const y = 3.38 + i * 0.62;
      s.addShape(pres.shapes.OVAL, { x: 0.6, y: y + 0.04, w: 0.4, h: 0.4, fill: { color: RB.mint }, line: { type: "none" } });
      s.addImage({ data: CIB[ic], x: 0.7, y: y + 0.14, w: 0.2, h: 0.2, altText: t });
      tx(s, [{ text: t, options: { bold: true, fontSize: 12, color: "FFFFFF", breakLine: true } }, { text: d, options: { fontSize: 9, color: RB.soft } }],
        { x: 1.12, y, w: 2.95, h: 0.5, valign: "middle" });
    });
    tx(s, "사전 준비 키트", { x: 0.6, y: 5.35, w: 3.3, h: 0.3, fontSize: 13, bold: true, color: RB.mint });
    KIT.forEach(([ic, t], i) => {
      const y = 5.72 + i * 0.33;
      s.addImage({ data: KI[ic], x: 0.68, y: y + 0.06, w: 0.18, h: 0.18, altText: t });
      tx(s, t, { x: 1.12, y, w: 2.8, h: 0.3, fontSize: 11, color: "FFFFFF", valign: "middle" });
    });

    // right top: severity traffic lights
    const RX = LW + 0.55, RW = 12.73 - RX;
    tx(s, "사안 분류", { x: RX, y: 0.5, w: 3, h: 0.32, fontSize: 14, bold: true, color: RB.ink });
    const cw = (RW - 0.3) / 3;
    SEV.forEach((v, i) => {
      const x = RX + i * (cw + 0.15), y = 0.95;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: cw, h: 2.2, rectRadius: 0.1, fill: { color: "FFFFFF" }, line: { type: "none" }, shadow: shadow() });
      s.addShape(pres.shapes.OVAL, { x: x + 0.22, y: y + 0.22, w: 0.55, h: 0.55, fill: { color: v.c }, line: { color: "FFFFFF", width: 3 } });
      tx(s, v.n, { x: x + 0.9, y: y + 0.22, w: cw - 1.0, h: 0.55, fontSize: 15, bold: true, color: RB.ink, valign: "middle" });
      tx(s, v.items.map((t, k) => ({ text: t, options: { bullet: true, breakLine: k < v.items.length - 1 } })),
        { x: x + 0.22, y: y + 0.92, w: cw - 0.4, h: 1.2, fontSize: 9.5, color: RB.mute, valign: "top", paraSpaceAfter: 2 });
    });

    // right bottom: timeline
    tx(s, "단계별 대응", { x: RX, y: 3.5, w: 3, h: 0.32, fontSize: 14, bold: true, color: RB.ink });
    const ty = 4.3, nw = RW / 5;
    s.addShape(pres.shapes.RECTANGLE, { x: RX + nw / 2, y: ty + 0.3, w: RW - nw, h: 0.1, fill: { color: RB.tint }, line: { type: "none" } });
    STG.forEach((st, i) => {
      const cx = RX + i * nw + nw / 2;
      s.addShape(pres.shapes.OVAL, { x: cx - 0.35, y: ty, w: 0.7, h: 0.7, fill: { color: st.c }, line: { color: "FFFFFF", width: 3 } });
      tx(s, st.no, { x: cx - 0.35, y: ty, w: 0.7, h: 0.7, fontSize: st.no.length > 1 ? 12 : 15, bold: true, color: st.t, align: "center", valign: "middle" });
      tx(s, [{ text: st.ko.replace(" · 이슈 진단", " · 진단"), options: { bold: true, color: RB.ink, fontSize: 12, breakLine: true } }, { text: st.en, options: { color: RB.blue, fontSize: 9 } }],
        { x: cx - nw / 2 + 0.05, y: ty + 0.85, w: nw - 0.1, h: 0.62, align: "center", valign: "top" });
      tx(s, st.d, { x: cx - nw / 2 + 0.08, y: ty + 1.5, w: nw - 0.16, h: 1.2, fontSize: 9.5, color: RB.mute, align: "center", valign: "top", lineSpacingMultiple: 1.05 });
    });
    s.addNotes("사안별 프로세스 매뉴얼화 3안(블루 분할형). 왼쪽 블루 패널에 목적과 사전 준비 키트, 오른쪽 위에 사안 분류 3단계, 아래에 0 → 3+ 대응 타임라인을 배치했습니다.");
  }

  // ════════════════════════════════════════════════════
  // 마무리 — 고객 템플릿(Mars 블루) 기준 2안
  // ════════════════════════════════════════════════════
  pres.addSection({ title: "마무리" });
  const T = { blue: "0000A0", yel: "F6C744", teal: "0A8F7F", mint: "1CCFC0", soft: "B9C0F5" };
  const frame = (s) => {
    s.background = { color: T.blue };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.09, h: 7.5, fill: { color: T.yel }, line: { type: "none" }, objectName: "tpl-edge" });
    tx(s, "THE YEAR OF MARS KOREA", { x: 0.6, y: 0.38, w: 6, h: 0.4, fontSize: 15, bold: true, color: "FFFFFF", fontFace: "Arial" });
    s.addShape(pres.shapes.LINE, { x: 0.63, y: 0.88, w: 1.0, h: 0, line: { color: T.teal, width: 4 } });
    tx(s, "HSMC", { x: 0.65, y: 6.3, w: 3, h: 0.7, fontSize: 32, color: T.mint, fontFace: "Arial", valign: "middle" });
  };
  // A안: 메시지 클로징
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "마무리" });
    frame(s);
    tx(s, "각 브랜드의 강점을,\n존중받는 기업의 이름으로", { x: 0.6, y: 2.2, w: 11.5, h: 1.9, fontSize: 42, bold: true,
      color: "FFFFFF", valign: "top", lineSpacingMultiple: 1.1, objectName: "closing-message" });
    tx(s, "전략과 실행이 하나로 연결된 파트너로, 한국마즈의 새로운 단계를 함께하겠습니다.",
      { x: 0.6, y: 4.3, w: 11.5, h: 0.45, fontSize: 17, color: T.soft });
    tx(s, "감사합니다", { x: 8.7, y: 6.3, w: 4.03, h: 0.7, fontSize: 24, bold: true, color: "FFFFFF", align: "right", valign: "middle" });
    s.addNotes("마무리 A안(메시지형). 과제 이해의 핵심 문장 '각 브랜드의 강점을 장기적인 기업 평판으로'를 우리의 약속으로 바꿔 마지막에 다시 들려주고, '감사합니다'는 오른쪽 아래에 둡니다.");
  }
  // B안: 감사 인사 + 3가지 약속
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "마무리" });
    frame(s);
    tx(s, "감사합니다", { x: 0.6, y: 2.3, w: 12.13, h: 1.2, fontSize: 60, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    const kws = ["Strategy & Execution", "Senior Expertise", "Industry & Corporate PR"];
    const kw = 3.6, kx0 = (13.333 - kw * 3) / 2;
    kws.forEach((k, i) => {
      const x = kx0 + i * kw;
      if (i > 0) s.addShape(pres.shapes.LINE, { x, y: 3.95, w: 0, h: 0.4, line: { color: "3A3ADB", width: 1 } });
      tx(s, k, { x, y: 3.9, w: kw, h: 0.5, fontSize: 16, bold: true, color: T.mint, align: "center", valign: "middle", fontFace: "Arial" });
    });
    tx(s, "한국마즈 기업 대외협력팀의 전략적 PR 파트너", { x: 0.6, y: 4.6, w: 12.13, h: 0.4, fontSize: 15, color: T.soft, align: "center" });
    s.addNotes("마무리 B안(감사 인사형). '감사합니다'를 중심에 두고, 아래에 앞서 말한 핵심 역량 3가지를 다시 한 줄로 정리했습니다.");
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})();
