const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/root/.claude/skills/synced/9c70af7d-f21e-45b0-861f-256fd392df01_b06159ab-021e-4d0a-b85a-9472fbc7d531/pptx/scripts/apply_theme.js");

const FONT = "맑은 고딕";
const THEME = {
  name: "Bond Proposal",
  headFontFace: FONT,
  bodyFontFace: FONT,
  colors: {
    dk1: "222831", lt1: "FFFFFF", dk2: "2E3440", lt2: "EEF1F5",
    accent1: "4E7AA3", accent2: "E3A23B", accent3: "8FB0D0",
    accent4: "C8414B", accent5: "2F6DB5", accent6: "7A8594",
    hlink: "4E7AA3", folHlink: "8FB0D0",
  },
};
const HEX = THEME.colors;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
pres.title = "채권 투자 제안서";
const C = pres.SchemeColor;

const DATE = "2026.12.07";
const FOOT = `※ 본 자료의 수익률·단가·환율·금액은 ${DATE} 예상가격 기준이며 실제 매매 시 변동될 수 있습니다.`;

// ---------- Layouts ----------
pres.defineSlideMaster({
  title: "TITLE",
  background: { color: C.background1 },
  objects: [
    { rect: { x: 0.45, y: 0.9, w: 0.14, h: 2.3, fill: { color: C.text2 } } },
    { rect: { x: 0.45, y: 3.2, w: 0.14, h: 0.9, fill: { color: C.accent3 } } },
    { placeholder: { options: { name: "kicker", type: "body", x: 1.0, y: 1.6, w: 10, h: 0.5, fontSize: 18, bold: true, color: C.accent1, margin: 0 }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: 1.0, y: 2.1, w: 11, h: 1.3, fontSize: 44, bold: true, color: C.text1, margin: 0, valign: "top", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 1.0, y: 3.5, w: 11, h: 0.6, fontSize: 18, color: C.accent6, margin: 0 }, text: "" } },
  ],
});

pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  margin: [0.5, 0.5, 0.7, 0.5],
  objects: [
    { rect: { x: 0.45, y: 0.0, w: 0.14, h: 1.25, fill: { color: C.text2 } } },
    { rect: { x: 0.45, y: 1.25, w: 0.14, h: 0.65, fill: { color: C.accent3 } } },
    { placeholder: { options: { name: "kicker", type: "body", x: 1.0, y: 0.42, w: 6, h: 0.4, fontSize: 16, bold: true, color: C.accent1, margin: 0 }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: 1.0, y: 0.8, w: 11.3, h: 0.75, fontSize: 32, bold: true, color: C.text1, margin: 0, valign: "middle", align: "left" }, text: "" } },
    { text: { text: FOOT, options: { x: 1.0, y: 6.95, w: 10.5, h: 0.3, fontSize: 10, color: C.accent6, margin: 0 } } },
  ],
  slideNumber: { x: 12.3, y: 6.95, w: 0.6, h: 0.3, fontSize: 10, color: C.accent6, align: "right" },
});

// ---------- helpers ----------
function subhead(slide, text, x, y, w, right) {
  slide.addShape(pres.shapes.RECTANGLE, { x, y: y + 0.07, w: 0.07, h: 0.3, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: "subhead-mark" });
  slide.addText(text, { x: x + 0.18, y, w: w - 0.2, h: 0.44, fontSize: 18, bold: true, color: C.text1, margin: 0, valign: "middle", isTextBox: true });
  if (right) slide.addText(right, { x: x + w - 4, y, w: 4, h: 0.44, fontSize: 11, color: C.accent6, align: "right", margin: 0, valign: "middle", isTextBox: true });
}

const H = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.accent1 }, align: "center", valign: "middle" } });
const D = (t, o = {}) => ({ text: String(t), options: Object.assign({ align: "center", valign: "middle", color: C.text1 }, o) });
const G = (t, o = {}) => D(t, Object.assign({ fill: { color: C.background2 } }, o));

function table(slide, rows, opts) {
  slide.addTable(rows, Object.assign({
    fontFace: FONT, fontSize: 12, rowH: 0.42,
    border: { type: "solid", pt: 0.5, color: "D3D9E1" },
    margin: [0.02, 0.05, 0.02, 0.05],
  }, opts));
}

function highlight(slide, x, y, w, h) {
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { type: "none" }, line: { color: C.accent2, width: 2.25 }, objectName: "highlight" });
}

function card(slide, x, y, w, h, big, label, desc, bigColor) {
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: "card" });
  slide.addText(big, { x: x + 0.2, y, w: 1.45, h, fontSize: 22, bold: true, color: bigColor || C.accent1, margin: 0, valign: "middle", isTextBox: true });
  slide.addText([{ text: label, options: { fontSize: 13, bold: true, color: C.text1, breakLine: true } }, { text: desc, options: { fontSize: 10, color: C.accent6 } }],
    { x: x + 1.7, y: y + 0.05, w: w - 1.85, h: h - 0.1, margin: 0, valign: "middle", isTextBox: true });
}

// ---------- 1. Cover ----------
pres.addSection({ title: "표지" });
let s = pres.addSlide({ masterName: "TITLE", sectionTitle: "표지" });
s.addText("채권 투자 제안", { placeholder: "kicker" });
s.addText("국내·해외 국채 6종목 비교 제안서", { placeholder: "title" });
s.addText(`브라질 국채 · 미국 국채 · 한국 국고채  |  기준일 ${DATE}`, { placeholder: "body" });
// three category chips
[["브라질 국채", "고수익 · 비과세", C.accent4], ["미국 국채", "AA+ · 할인채", C.accent1], ["한국 국고채", "정부보증 · 저쿠폰", C.text2]].forEach((c, i) => {
  const x = 1.0 + i * 3.75;
  s.addShape(pres.shapes.RECTANGLE, { x, y: 4.85, w: 3.45, h: 1.25, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: `chip-${i}` });
  s.addShape(pres.shapes.OVAL, { x: x + 0.3, y: 5.22, w: 0.5, h: 0.5, fill: { color: c[2] }, line: { color: c[2] }, objectName: `chip-dot-${i}` });
  s.addText(String(i + 1), { x: x + 0.3, y: 5.22, w: 0.5, h: 0.5, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
  s.addText([{ text: c[0], options: { fontSize: 18, bold: true, color: C.text1, breakLine: true } }, { text: c[1], options: { fontSize: 12, color: C.accent6 } }], { x: x + 1.0, y: 5.0, w: 2.35, h: 0.95, margin: 0, valign: "middle", isTextBox: true });
});

// ---------- 2. Summary ----------
pres.addSection({ title: "요약" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "요약" });
s.addText("Summary", { placeholder: "kicker" });
s.addText("추천 채권 6선 한눈에 보기", { placeholder: "title" });
subhead(s, "관심 채권 List", 1.0, 1.95, 11.3, `(기준일 : ${DATE})`);
const sumRows = [
  [H("구분"), H("종목명"), H("신용등급"), H("발행일자"), H("만기일자"), H("잔존만기"), H("표면이율(%)"), H("매매수익률(%)"), H("연평균세전(%)"), H("과세구분")],
  [G("브라질\n국채(USD)", { rowspan: 2, bold: true }), D("BRAZIL 3.875 06/12/30"), D("BB"), D("2020-06-10"), D("2030-06-12"), D("3년 6개월"), D("3.875"), D("5.507"), D("5.518", { bold: true }), D("비과세")],
  [D("BRAZIL 3.75 09/12/31"), D("BB"), D("2021-07-07"), D("2031-09-12"), D("4년 9개월"), D("3.750"), D("5.712"), D("5.867", { bold: true, color: C.accent4 }), D("비과세")],
  [G("미국\n국채(USD)", { rowspan: 2, bold: true }), D("T 0.625 08/15/30"), D("AA+"), D("2020-08-17"), D("2030-08-15"), D("3년 8개월"), D("0.625"), D("4.512"), D("4.780", { bold: true }), D("15.4%")],
  [D("T 0.875 11/15/30"), D("AA+"), D("2020-11-16"), D("2030-11-15"), D("3년 11개월"), D("0.875"), D("4.536"), D("4.822", { bold: true }), D("15.4%")],
  [G("한국\n국고채(KRW)", { rowspan: 2, bold: true }), D("국고01375-3006(20-4)"), D("정부"), D("2020-06-10"), D("2030-06-10"), D("3년 6개월"), D("1.375"), D("3.670"), D("3.767", { bold: true }), D("이자15.4%", { fontSize: 10 })],
  [D("국고01375-2912(19-8)"), D("정부"), D("2019-12-10"), D("2029-12-10"), D("3년 0개월"), D("1.375"), D("3.643"), D("3.718", { bold: true }), D("이자15.4%", { fontSize: 10 })],
];
const sumW = [1.35, 2.1, 0.85, 1.1, 1.1, 1.05, 1.0, 1.05, 1.05, 0.95];
table(s, sumRows, { x: 0.95, y: 2.55, w: 11.6, colW: sumW, rowH: [0.5, 0.5, 0.5, 0.5, 0.5, 0.5, 0.5] });
highlight(s, 0.95 + 1.35, 3.55, 11.6 - 1.35, 0.5);
s.addText("※ 해외채권은 원화환산 기준. 매매수익률은 만기보유 기준이며, 연평균세전 = (세전 상환 원리금 – 매수금액) / 매수금액 × 365 / 일수",
  { x: 1.0, y: 6.25, w: 11.3, h: 0.35, fontSize: 10, color: C.accent6, margin: 0, isTextBox: true });

// ---------- detail slide builder ----------
function detail(cfg) {
  pres.addSection({ title: cfg.section });
  const sl = pres.addSlide({ masterName: "CONTENT", sectionTitle: cfg.section });
  sl.addText(cfg.kicker, { placeholder: "kicker" });
  sl.addText(cfg.title, { placeholder: "title" });

  subhead(sl, "종목 기본 정보", 1.0, 1.95, 11.3, `(기준일 : ${DATE})`);
  table(sl, cfg.info, { x: 0.95, y: 2.5, w: 11.6, colW: cfg.infoW, rowH: 0.42 });

  subhead(sl, cfg.tradeTitle, 1.0, 4.0, 7.3);
  table(sl, cfg.trade, { x: 0.95, y: 4.55, w: 7.35, colW: cfg.tradeW, rowH: 0.42 });
  if (cfg.hlRow) highlight(sl, 0.95, 4.55 + 0.42 * cfg.hlRow, 7.35, 0.42);
  if (cfg.tradeNote) sl.addText(cfg.tradeNote, { x: 1.0, y: 5.95, w: 7.3, h: 0.8, fontSize: 10, color: C.accent6, margin: 0, valign: "top", isTextBox: true });

  cfg.cards.forEach((c, i) => card(sl, 8.65, 4.05 + i * 0.95, 3.9, 0.85, c[0], c[1], c[2], c[3]));
}

// ---------- 3. Brazil ----------
detail({
  section: "브라질 국채", kicker: "해외채권 · 브라질", title: "브라질 국채 — 비과세 고수익 달러채",
  infoW: [2.3, 1.55, 1.65, 1.15, 1.15, 1.05, 0.95, 0.9, 0.9],
  info: [
    [H("종목명"), H("종목코드"), H("무디스/S&P/피치"), H("발행일자"), H("만기일자"), H("잔존기간"), H("표면금리"), H("이자지급"), H("투자위험")],
    [G("BRAZIL 3.875 06/12/30", { bold: true }), D("US105756CC23"), D("Ba1 / BB / BB"), D("2020-06-10"), D("2030-06-12"), D("3년 6개월"), D("3.875%"), D("6개월"), D("매우높음", { color: C.accent4 })],
    [G("BRAZIL 3.75 09/12/31", { bold: true }), D("US105756CE88"), D("– / BB / BB"), D("2021-07-07"), D("2031-09-12"), D("4년 9개월"), D("3.750%"), D("6개월"), D("매우높음", { color: C.accent4 })],
  ],
  tradeTitle: "(예상) 매수 조건 — 원화환산 기준",
  tradeW: [2.15, 0.95, 1.05, 1.05, 1.05, 1.1],
  trade: [
    [H("종목명"), H("단가"), H("매매수익률"), H("연환산 세전"), H("연환산 세후"), H("연평균 세전")],
    [G("BRAZIL 3.875 06/12/30"), D("94.855"), D("5.507%"), D("5.518%"), D("5.518%"), D("5.518%", { bold: true })],
    [G("BRAZIL 3.75 09/12/31"), D("91.911"), D("5.712%"), D("5.867%"), D("5.867%"), D("5.867%", { bold: true, color: C.accent4 })],
  ],
  hlRow: 2,
  tradeNote: "· 예상 결제금액(USD 200,000, 환율 1,317.30원): 3.875%물 254,924,449원 / 3.75%물 244,508,886원\n· 증분 단위 USD 1,000 · 이표채 · SENIOR · CoCo 해당 없음",
  cards: [
    ["5.867%", "6종목 중 최고 수익률", "BRAZIL 3.75 09/12/31 연환산 세후 기준 (세전 = 세후)"],
    ["0%", "이자소득 비과세", "과세구분 비과세 — 세전·세후 수익률 동일"],
    ["BB", "투기등급 · 매우높은위험", "신용 및 원/달러 환율 변동 위험에 유의", C.accent4],
  ],
});

// ---------- 4. US ----------
detail({
  section: "미국 국채", kicker: "해외채권 · 미국", title: "미국 국채 — 최상위 신용의 저쿠폰 할인채",
  infoW: [2.3, 1.55, 1.65, 1.15, 1.15, 1.05, 0.95, 0.9, 0.9],
  info: [
    [H("종목명"), H("종목코드"), H("무디스/S&P/피치"), H("발행일자"), H("만기일자"), H("잔존기간"), H("표면금리"), H("이자지급"), H("투자위험")],
    [G("T 0.625 08/15/30", { bold: true }), D("US91282CAE12"), D("Aa1 / – / AA+"), D("2020-08-17"), D("2030-08-15"), D("3년 8개월"), D("0.625%"), D("6개월"), D("보통")],
    [G("T 0.875 11/15/30", { bold: true }), D("US91282CAV37"), D("Aa1 / – / AA+"), D("2020-11-16"), D("2030-11-15"), D("3년 11개월"), D("0.875%"), D("6개월"), D("보통")],
  ],
  tradeTitle: "(예상) 매수 조건 — 원화환산 기준",
  tradeW: [2.15, 0.95, 1.05, 1.05, 1.05, 1.1],
  trade: [
    [H("종목명"), H("단가"), H("매매수익률"), H("연환산 세전"), H("연환산 세후"), H("연평균 세전")],
    [G("T 0.625 08/15/30"), D("86.928"), D("4.512%"), D("5.547%"), D("4.693%"), D("4.780%", { bold: true })],
    [G("T 0.875 11/15/30"), D("86.936"), D("4.536%"), D("5.534%"), D("4.682%"), D("4.822%", { bold: true })],
  ],
  hlRow: 1,
  tradeNote: "· 예상 결제금액(USD 100, 환율 1,317.30원): 0.625%물 114,762원 / 0.875%물 114,591원\n· 증분 단위 USD 100 · 이표채 · SENIOR · CoCo 해당 없음",
  cards: [
    ["AA+", "최상위 신용등급", "무디스 Aa1 · 피치 AA+ — 6종목 중 해외 안전자산"],
    ["86.9", "할인 매수 → 100 상환", "저쿠폰으로 단가가 낮아 만기까지 가격 회복분이 주된 수익원"],
    ["4.69%", "연환산 세후 수익률", "0.625%물 · 개인과세 15.4% 반영"],
  ],
});

// ---------- 5. KTB ----------
detail({
  section: "한국 국고채", kicker: "국채 · 한국", title: "한국 국고채 — 정부보증 저쿠폰 절세형",
  infoW: [2.6, 1.3, 1.4, 1.4, 1.3, 1.2, 2.4],
  info: [
    [H("종목명"), H("신용등급"), H("발행일자"), H("만기일자"), H("잔존만기"), H("표면이율"), H("특징")],
    [G("국고01375-3006(20-4)", { bold: true }), D("정부"), D("2020-06-10"), D("2030-06-10"), D("3년 6개월"), D("1.375%"), D("대한민국 정부 보증 채권")],
    [G("국고01375-2912(19-8)", { bold: true }), D("정부"), D("2019-12-10"), D("2029-12-10"), D("3년 0개월"), D("1.375%"), D("대한민국 정부 보증 채권")],
  ],
  tradeTitle: "(예상) 매수 조건 — 원화",
  tradeW: [2.55, 1.6, 1.6, 1.6],
  trade: [
    [H("종목명"), H("매수수익률"), H("연환산"), H("연평균")],
    [G("국고01375-3006(20-4)"), D("3.670%"), D("4.184%", { bold: true, color: C.accent1 }), D("3.767%", { bold: true })],
    [G("국고01375-2912(19-8)"), D("3.643%"), D("4.129%", { bold: true }), D("3.718%", { bold: true })],
  ],
  hlRow: 1,
  tradeNote: "· 원화 투자로 환율 변동 위험 없음 · 콜옵션 없음\n· 표면이자(1.375%)에만 과세되는 저쿠폰 구조",
  cards: [
    ["정부", "대한민국 정부 보증", "신용위험이 가장 낮은 원화 안전자산"],
    ["4.184%", "연환산 수익률", "국고01375-3006(20-4) 기준 · 매수수익률 3.670%"],
    ["3년", "짧은 만기 선택 가능", "2029.12 / 2030.06 만기로 자금 계획에 맞춰 선택"],
  ],
});

// ---------- 6. Comparison ----------
pres.addSection({ title: "비교 및 제안" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "비교 및 제안" });
s.addText("Comparison", { placeholder: "kicker" });
s.addText("투자 성향별 추천 포트폴리오", { placeholder: "title" });
subhead(s, "연평균 세전 수익률 비교", 1.0, 1.95, 6.6);
s.addChart(pres.charts.BAR, [{
  name: "연평균 세전(%)",
  labels: ["BRAZIL 3.75 '31", "BRAZIL 3.875 '30", "T 0.875 '30", "T 0.625 '30", "국고 20-4 '30", "국고 19-8 '29"],
  values: [5.867, 5.518, 4.822, 4.780, 3.767, 3.718],
}], {
  x: 0.95, y: 2.45, w: 6.7, h: 4.3, barDir: "bar", catAxisOrientation: "maxMin",
  chartColors: [HEX.accent4, HEX.accent4, HEX.accent1, HEX.accent1, HEX.dk2, HEX.dk2],
  varyColors: true,
  showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.000\"%\"", dataLabelFontSize: 12, dataLabelColor: C.text1, dataLabelFontFace: "+mn-lt",
  catAxisLabelFontSize: 12, catAxisLabelColor: C.text1, catAxisLabelFontFace: "+mn-lt",
  valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 7,
  valGridLine: { style: "none" }, catGridLine: { style: "none" },
  showLegend: false, barGapWidthPct: 60,
});

subhead(s, "추천 제안", 8.0, 1.95, 4.5);
[
  ["안정형", "한국 국고채", "정부보증 · 환위험 없음 · 연환산 4.1%대", C.text2],
  ["균형형", "미국 국채", "AA+ 달러자산 · 연평균 세전 4.8%대", C.accent1],
  ["수익추구형", "브라질 국채", "비과세 · 연환산 5.5~5.9% · 고위험", C.accent4],
].forEach((r, i) => {
  const y = 2.5 + i * 1.45;
  s.addShape(pres.shapes.RECTANGLE, { x: 8.0, y, w: 4.55, h: 1.3, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: `rec-${i}` });
  s.addShape(pres.shapes.OVAL, { x: 8.2, y: y + 0.3, w: 0.7, h: 0.7, fill: { color: r[3] }, line: { color: r[3] }, objectName: `rec-dot-${i}` });
  s.addText(String(i + 1), { x: 8.2, y: y + 0.3, w: 0.7, h: 0.7, fontSize: 20, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
  s.addText([
    { text: r[0] + "  ", options: { fontSize: 12, color: C.accent6, bold: true } },
    { text: r[1], options: { fontSize: 18, bold: true, color: C.text1, breakLine: true } },
    { text: r[2], options: { fontSize: 12, color: C.accent6 } },
  ], { x: 9.1, y: y + 0.15, w: 3.35, h: 1.0, margin: 0, valign: "middle", isTextBox: true });
});

// ---------- 7. Notice ----------
pres.addSection({ title: "유의사항" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "유의사항" });
s.addText("Notice", { placeholder: "kicker" });
s.addText("투자 유의사항", { placeholder: "title" });
[
  ["가격 변동", "상기 (예상) 중개 정보의 수익률, 단가, 환율 및 금액은 예상가격(단가) 기준이며 실제 중개 시 변동될 수 있습니다."],
  ["중도 매도", "제시된 수익률은 만기일 기준 수익률이며, 만기 전 환매 시 시장금리 변동에 따라 수익률 변동이 발생할 수 있습니다."],
  ["환율 위험", "해외채권(USD)은 원화환산 기준이며, 원/달러 환율 변동에 따라 원화 기준 수익률이 달라질 수 있습니다."],
  ["신용 위험", "브라질 국채는 투기등급(BB)으로 '매우높은위험' 상품입니다. 발행국 신용도 변화에 따른 가격 하락 위험이 있습니다."],
  ["정보의 한계", "본 자료의 정보는 신뢰할 만한 자료에 바탕을 두고 있으나 정확성과 완전함은 보장되지 않으며 미래의 성과를 보장하지 않습니다."],
].forEach((r, i) => {
  const y = 2.0 + i * 0.92;
  s.addShape(pres.shapes.OVAL, { x: 1.0, y: y + 0.1, w: 0.55, h: 0.55, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: `notice-dot-${i}` });
  s.addText(String(i + 1), { x: 1.0, y: y + 0.1, w: 0.55, h: 0.55, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
  s.addText(r[0], { x: 1.8, y, w: 1.7, h: 0.75, fontSize: 16, bold: true, color: C.text1, margin: 0, valign: "middle", isTextBox: true });
  s.addText(r[1], { x: 3.5, y, w: 8.9, h: 0.75, fontSize: 14, color: C.text1, margin: 0, valign: "middle", isTextBox: true });
});

(async () => {
  const out = "/home/user/-/proposal/채권투자제안서_20261207.pptx";
  await pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
  console.log("ok");
})();
