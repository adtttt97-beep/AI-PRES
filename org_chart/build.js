const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const { FaCompass, FaBolt, FaLink, FaUser, FaChartLine, FaUserTie, FaBuilding } = require("react-icons/fa6");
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
  // 과제 이해 A안 — 좌: 배경·과제·목표 / 우: 이미지 위 브랜드 포트폴리오
  // ════════════════════════════════════════════════════
  pres.addSection({ title: "과제 이해" });
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "과제 이해" });
    tx(s, "과제 이해", { x: 0.6, y: 0.5, w: 4, h: 0.3, fontSize: 12, bold: true, color: EXE });
    tx(s, "강한 브랜드를, 존중받는 기업 평판으로", { x: 0.6, y: 0.82, w: 12.1, h: 0.6, fontSize: 28, bold: true, color: INK });
    tx(s, "Mars Korea 2027 기업 PR 대행사 제안요청 핵심 정리", { x: 0.6, y: 1.45, w: 12.1, h: 0.35, fontSize: 14, color: MUTE });

    // Left: context rows
    const L = 0.6, LW = 5.65, y0 = 2.1, rh = 1.3;
    s.addShape(pres.shapes.LINE, { x: L, y: y0, w: LW, h: 0, line: { color: INK, width: 1.25 } });
    ctx.forEach((c, i) => {
      const y = y0 + i * rh;
      tx(s, [
        { text: c.lab, options: { bold: true, color: EXE, fontSize: 15, breakLine: true } },
        { text: c.en, options: { color: MUTE, fontSize: 10 } },
      ], { x: L, y: y + 0.2, w: 1.0, h: 0.6, valign: "top" });
      tx(s, c.h, { x: L + 1.1, y: y + 0.2, w: LW - 1.1, h: 0.36, fontSize: 15, bold: true, color: INK, valign: "top" });
      tx(s, c.d, { x: L + 1.1, y: y + 0.6, w: LW - 1.1, h: 0.6, fontSize: 12, color: MUTE, lineSpacingMultiple: 1.12, valign: "top" });
      s.addShape(pres.shapes.LINE, { x: L, y: y + rh, w: LW, h: 0, line: { color: i === 2 ? INK : LINE, width: i === 2 ? 1.25 : 0.75 } });
    });
    // keywords
    const ky = y0 + rh * 3 + 0.3;
    tx(s, "핵심 키워드", { x: L, y: ky, w: 1.0, h: 0.34, fontSize: 11, bold: true, color: INK, valign: "middle" });
    let kx = L + 1.1;
    keywords.forEach((k) => {
      const w = 0.4 + k.length * 0.16;
      s.addShape(pres.shapes.RECTANGLE, { x: kx, y: ky, w, h: 0.34, fill: { color: INK }, line: { type: "none" } });
      tx(s, k, { x: kx, y: ky, w, h: 0.34, fontSize: 11, bold: true, color: WHITE, align: "center", valign: "middle" });
      kx += w + 0.1;
    });

    // Right: faint product image + portfolio
    const R = 6.65, RW = 12.73 - R, ry = 2.1, rhh = 4.8;
    s.addImage({ data: await phImg(RW, rhh, PH_LABEL), x: R, y: ry, w: RW, h: rhh, transparency: 55,
      altText: "Mars Korea 제품 이미지", objectName: "product-bg-A" });
    tx(s, [
      { text: "대상 스낵 브랜드", options: { bold: true, color: INK, fontSize: 15 } },
      { text: "   6개 카테고리 · 10개 브랜드", options: { color: MUTE, fontSize: 11 } },
    ], { x: R + 0.3, y: ry + 0.25, w: RW - 0.6, h: 0.4, valign: "middle" });
    const gx = R + 0.3, gw = (RW - 0.6 - 0.15) / 2, gh = 1.08, gy = ry + 0.8;
    portfolio.forEach((p, i) => {
      const x = gx + (i % 2) * (gw + 0.15), y = gy + Math.floor(i / 2) * (gh + 0.12);
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: gw, h: gh, fill: { color: WHITE, transparency: 8 }, line: { type: "none" },
        objectName: `brand-cell-${i + 1}` });
      tx(s, p.cat, { x: x + 0.2, y: y + 0.14, w: gw - 0.4, h: 0.26, fontSize: 10, bold: true, color: MUTE });
      tx(s, p.b.join("  ·  "), { x: x + 0.2, y: y + 0.42, w: gw - 0.4, h: 0.55, fontSize: p.b.length > 3 ? 12 : 14,
        bold: true, color: INK, valign: "top", lineSpacingMultiple: 1.1 });
      if (p.k) s.addShape(pres.shapes.OVAL, { x: x + gw - 0.32, y: y + 0.18, w: 0.13, h: 0.13, fill: { color: EXE }, line: { type: "none" } });
    });
    s.addShape(pres.shapes.OVAL, { x: R + 0.32, y: ry + rhh - 0.33, w: 0.12, h: 0.12, fill: { color: EXE }, line: { type: "none" } });
    tx(s, "Kellanova 인수로 합류한 브랜드", { x: R + 0.52, y: ry + rhh - 0.42, w: 4, h: 0.3, fontSize: 10, color: INK, valign: "middle" });

    s.addNotes("과제 이해 A안. 왼쪽은 RFP의 배경·과제·목표, 오른쪽은 대상 브랜드 포트폴리오입니다. 오른쪽 회색 이미지는 자리 표시용입니다. 우클릭 › 그림 바꾸기로 제품 이미지를 넣고, 그림 서식 › 투명도 55~70%로 조정하세요. 주황 점은 Kellanova 인수로 합류한 브랜드(Kellogg's, Pringles)입니다.");
  }

  // ════════════════════════════════════════════════════
  // 과제 이해 B안 — 상단 이미지 밴드 + 3단 흐름 + 포트폴리오 스트립
  // ════════════════════════════════════════════════════
  {
    const s = pres.addSlide({ masterName: "PLAIN", sectionTitle: "과제 이해" });
    const bandH = 2.55;
    s.addImage({ data: await phImg(13.333, bandH, PH_LABEL), x: 0, y: 0, w: 13.333, h: bandH, transparency: 60,
      altText: "Mars Korea 제품 이미지", objectName: "product-bg-B" });
    tx(s, "과제 이해", { x: 0.6, y: 0.5, w: 4, h: 0.3, fontSize: 12, bold: true, color: EXE });
    tx(s, "각 브랜드의 강점을\n장기적인 기업 평판으로", { x: 0.6, y: 0.85, w: 8, h: 1.25, fontSize: 30, bold: true, color: INK,
      lineSpacingMultiple: 1.05, valign: "top" });
    // keyword tags right side of band
    let kx = 12.73;
    [...keywords].reverse().forEach((k) => {
      const w = 0.4 + k.length * 0.16;
      kx -= w;
      s.addShape(pres.shapes.RECTANGLE, { x: kx, y: 1.75, w, h: 0.34, fill: { color: INK }, line: { type: "none" } });
      tx(s, k, { x: kx, y: 1.75, w, h: 0.34, fontSize: 11, bold: true, color: WHITE, align: "center", valign: "middle" });
      kx -= 0.1;
    });
    tx(s, "핵심 키워드", { x: kx - 1.1, y: 1.75, w: 1.0, h: 0.34, fontSize: 11, bold: true, color: INK, align: "right", valign: "middle" });

    // 3-step: 배경 → 과제 → 목표
    const y = 2.95, gap = 0.5, cw = (12.13 - gap * 2) / 3;
    ctx.forEach((c, i) => {
      const x = 0.6 + i * (cw + gap);
      s.addShape(pres.shapes.LINE, { x, y, w: cw, h: 0, line: { color: i === 2 ? EXE : INK, width: 1.25 } });
      tx(s, [
        { text: c.lab + "  ", options: { bold: true, color: EXE } },
        { text: c.en, options: { color: MUTE } },
      ], { x, y: y + 0.15, w: cw, h: 0.3, fontSize: 12 });
      tx(s, c.h, { x, y: y + 0.5, w: cw, h: 0.72, fontSize: 16, bold: true, color: INK, valign: "top", lineSpacingMultiple: 1.08 });
      tx(s, c.d, { x, y: y + 1.25, w: cw, h: 0.62, fontSize: 12, color: MUTE, valign: "top", lineSpacingMultiple: 1.12 });
      if (i < 2) tx(s, "→", { x: x + cw, y: y + 0.5, w: gap, h: 0.4, fontSize: 18, color: "B3B9C5", align: "center", valign: "middle" });
    });

    // Portfolio strip
    const py = 5.2, ph = 1.6;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: py, w: 12.13, h: ph, fill: { color: BG2 }, line: { type: "none" }, objectName: "portfolio" });
    tx(s, [
      { text: "대상 스낵 브랜드", options: { bold: true, color: INK, fontSize: 13, breakLine: true } },
      { text: "6개 카테고리\n10개 브랜드", options: { color: MUTE, fontSize: 11 } },
    ], { x: 0.85, y: py + 0.25, w: 1.6, h: 1.1, valign: "top", paraSpaceAfter: 4 });
    const cx0 = 2.55, wts = [2.1, 1, 1.25, 1.05, 0.9, 1], tot = wts.reduce((a, b) => a + b, 0);
    const avail = 12.73 - 0.2 - cx0;
    portfolio.forEach((p, i) => {
      const x = cx0 + wts.slice(0, i).reduce((a, b) => a + b, 0) / tot * avail, cwd = wts[i] / tot * avail;
      s.addShape(pres.shapes.LINE, { x, y: py + 0.28, w: 0, h: ph - 0.56, line: { color: "C3C8D1", width: 0.75 } });
      tx(s, p.cat, { x: x + 0.15, y: py + 0.25, w: cwd - 0.25, h: 0.45, fontSize: 10, bold: true, color: MUTE, valign: "top" });
      tx(s, p.b.length > 3 ? "Snickers · M&M's · Twix\nDove · Maltesers" : p.b.join("\n"), { x: x + 0.15, y: py + 0.72, w: cwd - 0.25, h: 0.8, fontSize: 13,
        bold: true, color: p.k ? EXE : INK, valign: "top", lineSpacingMultiple: 1.05 });
    });
    tx(s, "주황 표기: Kellanova 인수로 합류한 브랜드", { x: 0.6, y: py + ph + 0.08, w: 6, h: 0.25, fontSize: 10, color: MUTE });

    s.addNotes("과제 이해 B안. 상단 밴드에 제품 이미지를 은은하게 깔고 핵심 메시지를 올렸습니다. 회색 이미지는 자리 표시용이며 우클릭 › 그림 바꾸기로 교체 후 투명도 60~75%를 권장합니다. 중단은 배경 → 과제 → 목표, 하단은 대상 브랜드입니다. 주황 브랜드는 Kellanova 인수로 합류한 브랜드입니다.");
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

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})();
