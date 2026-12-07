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
pres.title = "채권 투자 제안서 (1장 요약)";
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


pres.addSection({ title: "요약" });
const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "요약" });
s.addText("채권 투자 제안", { placeholder: "kicker" });
s.addText("국내·해외 국채 6종목 비교 제안", { placeholder: "title" });
subhead(s, "추천 채권 List", 1.0, 1.68, 11.55, `(기준일 : ${DATE})`);
const rows = [
  [H("구분"), H("종목명"), H("신용등급"), H("만기일자"), H("잔존만기"), H("표면이율(%)"), H("매매수익률(%)"), H("연환산세전(%)"), H("연평균세전(%)"), H("과세구분")],
  [G("브라질\n국채(USD)", { rowspan: 2, bold: true }), D("BRAZIL 3.875 06/12/30"), D("BB"), D("2030-06-12"), D("3년 6개월"), D("3.875"), D("5.507"), D("5.518"), D("5.518", { bold: true }), D("비과세")],
  [D("BRAZIL 3.75 09/12/31"), D("BB"), D("2031-09-12"), D("4년 9개월"), D("3.750"), D("5.712"), D("5.867"), D("5.867", { bold: true, color: C.accent4 }), D("비과세")],
  [G("미국\n국채(USD)", { rowspan: 2, bold: true }), D("T 0.625 08/15/30"), D("AA+"), D("2030-08-15"), D("3년 8개월"), D("0.625"), D("4.512"), D("5.547"), D("4.780", { bold: true }), D("15.4%")],
  [D("T 0.875 11/15/30"), D("AA+"), D("2030-11-15"), D("3년 11개월"), D("0.875"), D("4.536"), D("5.534"), D("4.822", { bold: true }), D("15.4%")],
  [G("한국\n국고채(KRW)", { rowspan: 2, bold: true }), D("국고01375-3006(20-4)"), D("정부"), D("2030-06-10"), D("3년 6개월"), D("1.375"), D("3.670"), D("4.184"), D("3.767", { bold: true }), D("15.4%*")],
  [D("국고01375-2912(19-8)"), D("정부"), D("2029-12-10"), D("3년 0개월"), D("1.375"), D("3.643"), D("4.129"), D("3.718", { bold: true }), D("15.4%*")],
];
table(s, rows, { fontSize: 11, x: 0.95, y: 2.2, w: 11.6, colW: [1.35, 2.2, 0.95, 1.15, 1.1, 1.0, 1.0, 1.0, 1.0, 0.85], rowH: [0.5, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42] });
highlight(s, 0.95 + 1.35, 2.2 + 0.5 + 0.42, 11.6 - 1.35, 0.42);

subhead(s, "투자 성향별 제안", 1.0, 5.55, 11.55);
[
  ["안정형", "한국 국고채", "정부보증 · 환위험 없음 · 연환산 4.1%대", C.text2],
  ["균형형", "미국 국채", "AA+ · 할인채 · 연평균 세전 4.8%대", C.accent1],
  ["수익추구형", "브라질 국채", "비과세 · 연환산 5.5~5.9% · 매우높은위험", C.accent4],
].forEach((r, i) => {
  const x = 0.95 + i * 3.94, y = 6.05, w = 3.72, h = 0.8;
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: `rec-${i}` });
  s.addShape(pres.shapes.OVAL, { x: x + 0.18, y: y + 0.13, w: 0.54, h: 0.54, fill: { color: r[3] }, line: { color: r[3] }, objectName: `rec-dot-${i}` });
  s.addText(String(i + 1), { x: x + 0.18, y: y + 0.13, w: 0.54, h: 0.54, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
  s.addText([
    { text: r[0] + "  ", options: { fontSize: 11, bold: true, color: C.accent6 } },
    { text: r[1], options: { fontSize: 16, bold: true, color: C.text1, breakLine: true } },
    { text: r[2], options: { fontSize: 10.5, color: C.accent6 } },
  ], { x: x + 0.88, y: y + 0.05, w: w - 0.98, h: h - 0.1, margin: 0, valign: "middle", isTextBox: true });
});
s.addText("※ 해외채권은 원화환산 기준(환율 1,317.30원). 매매수익률은 만기보유 기준이며 중도 매도 시 시장금리·환율에 따라 달라질 수 있습니다. 브라질 국채는 투기등급(BB). *국고채는 표면이자만 과세.",
  { x: 1.0, y: 5.22, w: 11.5, h: 0.28, fontSize: 9.5, color: C.accent6, margin: 0, isTextBox: true });

(async () => {
  const out = "/home/user/-/proposal/채권투자제안서_1장요약_20261207.pptx";
  await pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
  console.log("ok");
})();
