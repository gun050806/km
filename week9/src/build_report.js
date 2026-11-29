// 9주차(실험 8) 편광 결과 레포트 생성 스크립트
// 실행: python3 src/analysis.py && node src/build_report.js && python3 src/add_charts.py
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell,
  AlignmentType, WidthType, BorderStyle, ShadingType, PageBreak, VerticalAlign,
  Math: OMath, MathRun, MathFraction, MathSuperScript, MathSubScript, MathRadical,
} = require("docx");

const ROOT = path.resolve(__dirname, "..");
const R = JSON.parse(fs.readFileSync(path.join(ROOT, "src", "results.json"), "utf8"));
const FONT = "맑은 고딕";
const CONTENT_W = 9026; // A4 - 좌우 여백 1440*2

// ---------- 서식 도우미 ----------
const t = (text, o = {}) => new TextRun({ text, font: FONT, ...o });
const sup = (text) => t(text, { superScript: true });
const sub = (text) => t(text, { subScript: true });

function P(children, o = {}) {
  if (typeof children === "string") children = [t(children)];
  return new Paragraph({ children, spacing: { after: 120, line: 300 }, ...o });
}
const body = (children, indent = 440) =>
  P(children, { indent: { left: indent }, alignment: AlignmentType.JUSTIFIED });
const section = (text) =>
  P([t(text, { size: 28, bold: true })], { spacing: { before: 360, after: 160 }, keepNext: true });
const sub1 = (text) =>
  P([t(text, { bold: true })], { indent: { left: 440 }, spacing: { before: 240, after: 100 }, keepNext: true });
const note = (children) =>
  P(typeof children === "string" ? [t(children, { size: 19, color: "444444" })] : children,
    { indent: { left: 440 }, spacing: { after: 100 }, keepNext: true });
const blank = () => P("");

// 과학적 표기: 1.045×10⁻⁴
function sciRuns(x, digits = 3, o = {}) {
  if (x === 0) return [t("0", o)];
  const neg = x < 0;
  const e = Math.floor(Math.log10(Math.abs(x)));
  const m = (Math.abs(x) / 10 ** e).toFixed(digits);
  return [t(`${neg ? "−" : ""}${m}×10`, o), t(String(e).replace("-", "−"), { ...o, superScript: true })];
}
const fx = (x, d) => x.toFixed(d);

// 수식
const mr = (s) => new MathRun(s);
const frac = (n, d) => new MathFraction({ numerator: n, denominator: d });
const pow = (base, e) => new MathSuperScript({ children: base, superScript: e });
const subm = (base, s) => new MathSubScript({ children: base, subScript: s });
const sqrt = (c) => new MathRadical({ children: c });
const mu0 = () => subm([mr("μ")], [mr("0")]);
function eq(children, label, prefix) {
  const runs = prefix ? [t(prefix + "   ")] : [];
  runs.push(new OMath({ children }));
  if (label) runs.push(t(`        ${label}`, { size: 19, color: "555555" }));
  return new Paragraph({ children: runs, alignment: AlignmentType.CENTER, spacing: { before: 80, after: 160 } });
}

// 표
const border = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
const borders = { top: border, bottom: border, left: border, right: border };
function cell(content, w, o = {}) {
  const runs = typeof content === "string" ? [t(content, { size: 19, bold: !!o.head })] : content;
  return new TableCell({
    borders, width: { size: w, type: WidthType.DXA },
    margins: { top: 60, bottom: 60, left: 80, right: 80 },
    verticalAlign: VerticalAlign.CENTER,
    columnSpan: o.span, rowSpan: o.rowSpan,
    shading: o.head ? { fill: "EDEDED", type: ShadingType.CLEAR, color: "auto" } : undefined,
    children: [new Paragraph({ children: runs, alignment: AlignmentType.CENTER, keepNext: o.keep !== false })],
  });
}
function table(widths, rows) {
  const total = widths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: total, type: WidthType.DXA }, columnWidths: widths,
    alignment: AlignmentType.CENTER, rows,
  });
}
const sci = (x, d = 3) => sciRuns(x, d, { size: 19 });
const K = (i, a) => ({ keep: i < a.length - 1 }); // 표의 마지막 행만 다음 내용과 분리 허용

// Word 차트 자리표시자 (src/add_charts.py 가 실제 차트로 교체)
function chartFig(n, caption) {
  return [
    P([t(`[[CHART:${n}]]`)], { alignment: AlignmentType.CENTER, keepNext: true }),
    P([t(caption, { size: 19, bold: true })], { alignment: AlignmentType.CENTER, spacing: { after: 240 } }),
  ];
}

// 매뉴얼에서 캡처한 그림 (png/jpg, 원본 픽셀 크기를 넘겨받음)
function figure(file, caption, widthIn, wPx, hPx) {
  const w = Math.round(widthIn * 96), h = Math.round((w * hPx) / wPx);
  return [
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 160, after: 60 }, keepNext: true,
      children: [new ImageRun({ type: file.endsWith(".png") ? "png" : "jpg", data: fs.readFileSync(path.join(ROOT, "fig", file)),
        transformation: { width: w, height: h }, altText: { title: caption, description: caption, name: file } })] }),
    P([t(caption, { size: 19, bold: true })], { alignment: AlignmentType.CENTER, spacing: { after: 240 } }),
  ];
}

// ---------- 표: 조에서 정리한 표(사진)와 같은 모양 ----------
const HEAD_FILL = "E8E8E8";
const runsOf = (parts, o) => parts.map((p) => (Array.isArray(p) ? t(p[0], { ...o, subScript: true }) : t(p, o)));
function hcell(parts, w, o = {}) {
  return new TableCell({
    borders, width: { size: w, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER,
    margins: { top: 80, bottom: 80, left: 60, right: 60 },
    shading: { fill: HEAD_FILL, type: ShadingType.CLEAR, color: "auto" },
    children: [new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true,
      children: runsOf(typeof parts === "string" ? [parts] : parts, { size: o.size || 19, bold: true }) })],
  });
}
function bcell(text, w, o = {}) {
  return new TableCell({
    borders, width: { size: w, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, rowSpan: o.rowSpan,
    margins: { top: 100, bottom: 100, left: 60, right: 60 },
    children: [new Paragraph({ alignment: AlignmentType.CENTER, keepNext: o.keep !== false, children: [t(text, { size: o.size || 19 })] })],
  });
}
// 표 아래 설명: 한 줄에 들어가는 짧은 줄, 가운데 정렬, 아래첨자 사용
const below = (parts, last = false) => P(runsOf(parts, { size: 19, color: "444444" }),
  { alignment: AlignmentType.CENTER, spacing: { before: last ? 0 : 80, after: last ? 200 : 0 }, keepNext: !last });
const tableTitle = (parts) => P(runsOf(parts, { bold: true, size: 22 }), { indent: { left: 440 }, spacing: { before: 240, after: 100 }, keepNext: true });

// ---------- 데이터 ----------
const F = R.fit, FS = R.fit_shift, EXT = R.ext;
const maxs = EXT.filter((e) => e.kind === "최대"), mins = EXT.filter((e) => e.kind === "최소");
const rng = (arr, d) => `${fx(Math.min(...arr), d)}~${fx(Math.max(...arr), d)}`;
const sgn = (x, d) => (x < 0 ? `− ${fx(-x, d)}` : `+ ${fx(x, d)}`);

// (3) 최댓값과 최솟값 표
const w3 = [1700, 2200, 2300, 2320];
const extTable = table(w3, [
  new TableRow({ children: ["구분", "이론 각도 (°)", "측정 각도 (°)", "빛의 세기 (%)"].map((h, k) => hcell(h, w3[k])) }),
  ...EXT.map((e) => new TableRow({ children: [e.kind, String(e.ideal), fx(e.th, 1), fx(e.I, 1)].map((v, k) => bcell(v, w3[k])) })),
]);
// (4) 말러스 법칙 맞춤 결과 표
const w4 = [3420, 1700, 1700, 1700];
const fitTable = table(w4, [
  new TableRow({ children: [hcell("맞춤 식", w4[0]), hcell(["I", ["0"], " (%)"], w4[1]), hcell("절편 b (%)", w4[2]), hcell("결정계수 R²", w4[3])] }),
  new TableRow({ children: [bcell("I = I₀cos²θ + b", w4[0]), bcell(fx(F.a, 2), w4[1]), bcell(fx(F.b, 2), w4[2]), bcell(fx(F.r2, 4), w4[3])] }),
  new TableRow({ children: [bcell(`I = I₀cos²(θ − δ) + b,  δ = ${fx(FS.delta, 2)}°`, w4[0]), bcell(fx(FS.I0, 2), w4[1]), bcell(fx(FS.Ib, 2), w4[2]), bcell(fx(FS.r2, 4), w4[3])] }),
]);

// ---------- 수식 ----------
const cos2 = () => pow([mr("cos")], [mr("2")]);
const eqMalus = eq([mr("E"), mr("="), subm([mr("E")], [mr("0")]), mr("cos"), mr("θ"), mr(",    "), mr("I"), mr("∝"), pow([mr("E")], [mr("2")]),
  mr("   ⇒   "), mr("I"), mr("="), subm([mr("I")], [mr("0")]), cos2(), mr("θ")], "(말러스의 법칙)");

// ---------- 본문 ----------
const children = [
  P([t("9주차 레포트", { size: 20 })]),
  ...Array(6).fill(0).map(blank),
  P([t("편광 실험", { size: 52, bold: true })], { alignment: AlignmentType.CENTER }),
  ...Array(10).fill(0).map(blank),
  P("과목명: 일반물리실험II"), P("담당 조교: 이승윤 조교님"), P("학번: 20241501"), P("이름: 이건"),
  new Paragraph({ children: [new PageBreak()] }),

  P([t("실험 8. 편광 (Polarization)", { size: 32, bold: true })], { spacing: { after: 240 } }),

  section("1. 실험 목적"),
  body("두 편광자의 편광축이 이루는 각을 바꿔가며 두 편광자를 통과한 빛의 세기를 측정하도록 한다. 이를 통해 말러스의 법칙을 확인하고 빛의 편광에 대해 충분히 이해하도록 한다."),

  section("2. 데이터 정리"),
  tableTitle(["(1) 각도에 따른 빛의 세기"]),
  ...chartFig(1, "[그림 1] 각도(θ)에 따른 빛의 세기(I)"),
  below([`※ 검광자 P2를 0°에서 720°까지 두 바퀴 회전시키며 측정하였다. (측정값 ${R.n}개)`]),
  below([`※ 이론값: I = I`, ["0"], `cos²θ,  I`, ["0"], ` = ${fx(F.a, 2)} %`], true),
  tableTitle(["(2) cos²θ에 따른 빛의 세기"]),
  ...chartFig(2, "[그림 2] cos²θ에 따른 빛의 세기(I)"),
  below([`※ 추세선: I = ${fx(F.a, 3)}cos²θ ${sgn(F.b, 3)},  R² = ${fx(F.r2, 4)}`], true),
  tableTitle(["(3) 빛의 세기가 가장 크고 작은 지점"]),
  extTable,
  below(["※ 이론 각도를 중심으로 ±45° 구간에서 빛의 세기가 가장 크거나 작은 측정값을 골랐다."], true),
  tableTitle(["(4) 말러스 법칙 맞춤 결과"]),
  fitTable,
  below(["※ δ는 회전 센서의 0°와 두 편광축이 나란한 각도 사이의 어긋남이다."], true),

  section("3. 결과 분석"),
  body("빛은 [그림 3]과 같이 전기장(E)과 자기장(B)이 서로 수직한 방향으로 진동하면서 진행하는 전자기파이며 진동 방향이 진행 방향에 수직한 횡파이다. 편광되지 않은 빛은 진행 방향에 수직한 평면에서 모든 방향으로 진동하지만 편광자를 지나면 한 방향으로만 진동하게 되는데 이를 평면 편광이라고 한다."),
  ...figure("manual_fig1_wave.png", "[그림 3] 전자기파의 전기장과 자기장", 3.6, 861, 375),
  body("[그림 4]와 같이 편광자 P1을 지난 세기 I₀의 빛이 검광자 P2를 지날 때 두 편광축이 이루는 각을 θ라고 하면 검광자를 통과하는 것은 전기장의 cosθ 성분뿐이다. 빛의 세기는 전기장의 제곱에 비례하기 때문에 검광자를 통과한 빛의 세기는 다음과 같고 이를 말러스의 법칙이라고 한다."),
  ...figure("manual_fig3_polarizer.png", "[그림 4] 편광자(P1)와 검광자(P2)를 지나는 빛", 3.6, 736, 310),
  eqMalus,
  body("그러므로 cos²θ를 가로축으로 빛의 세기를 세로축으로 그래프를 그리면 원점을 지나고 기울기가 I₀인 직선이 되어야 한다."),
  body(`먼저 [그림 1]을 보면 검광자를 0°에서 720°까지 두 바퀴 돌리는 동안 빛의 세기가 cos²θ의 모양으로 네 번 커졌다 작아지는 것을 확인할 수 있다. 빛의 세기는 두 편광축이 나란한 0°, 180°, 360°, 540°, 720° 부근에서 ${rng(maxs.map((e) => e.I), 1)}%로 가장 컸고 두 편광축이 수직한 90°, 270°, 450°, 630° 부근에서 ${rng(mins.map((e) => e.I), 1)}%로 거의 0이 되었다. 이는 cos²θ가 180°마다 같은 값을 가지기 때문이며 측정값이 이론 곡선 I₀cos²θ와 거의 겹치는 것을 보면 말러스의 법칙이 성립함을 알 수 있다. 다음으로 [그림 2]와 같이 cos²θ를 가로축으로 빛의 세기를 나타내면 측정값이 거의 한 직선 위에 놓였다. 추세선은 I = ${fx(F.a, 3)}cos²θ ${sgn(F.b, 3)}이고 결정계수 R²가 ${fx(F.r2, 4)}로 1에 매우 가까웠으며 절편이 거의 0이기 때문에 빛의 세기가 cos²θ에 정비례한다는 것을 확인할 수 있다. 이때 기울기 ${fx(F.a, 2)}%가 첫 번째 편광자를 통과한 빛의 세기 I₀에 해당하며 빛의 세기가 가장 컸던 값들의 평균 ${fx(R.I0, 2)}%와도 거의 같았다. 다만 [그림 2]를 자세히 보면 cos²θ가 커질 때와 작아질 때의 점들이 두 갈래로 조금 나뉘는데 이는 회전 센서의 0°가 실제 두 편광축이 나란한 각도와 약 ${fx(FS.delta, 2)}° 어긋나 있었기 때문이라고 생각한다. 이 어긋남 δ를 고려해 I = I₀cos²(θ − δ) + b로 맞추면 R²가 ${fx(FS.r2, 4)}까지 커졌다.`),

  section("4. 토의"),
  sub1("(1) 실험 검토"),
  body(`이번 실험에서는 두 편광자의 편광축이 이루는 각을 0°에서 720°까지 바꿔가며 두 편광자를 통과한 빛의 세기를 측정하였다. 이를 통해 빛의 세기가 두 편광축이 나란할 때 가장 크고 수직할 때 0에 가까워지며 cos²θ에 정비례한다는 말러스의 법칙을 확인할 수 있었다. cos²θ에 따른 빛의 세기 그래프의 R²가 ${fx(F.r2, 4)}로 매우 높게 나왔기 때문에 실험이 잘 진행되었다고 생각한다.`, 800),
  sub1("(2) 오차 분석 및 개선 방안"),
  body(`[그림 2]에서 측정값이 직선에서 조금씩 벗어나고 두 갈래로 나뉜 것을 보면 실험과정에서 오차가 발생한 것을 알 수 있다. 이러한 오차의 원인으로는 회전 센서의 0°를 두 편광축이 정확히 나란한 위치에 맞추지 못해 각도가 약 ${fx(FS.delta, 2)}° 어긋난 것이 가장 크다고 생각한다. 또한 편광자를 손으로 돌렸기 때문에 회전 속도가 일정하지 않았고 206.7°, 212.4°, 479.2°, 484.4° 부근처럼 같은 각도에서 빛의 세기가 여러 번 기록된 구간이 있는 것을 보면 회전이 잠시 멈추거나 고무링이 미끄러졌을 가능성도 있다고 생각한다. 그리고 두 편광축이 수직일 때도 빛의 세기가 ${rng(mins.map((e) => e.I), 1)}%로 완전히 0이 되지 않았는데 이는 편광자가 완벽하지 않거나 주변의 빛이 광감지기에 들어갔기 때문이라고 생각한다. 오차를 개선하기 위해 측정 전에 두 편광축이 나란한 위치를 찾아 각도의 0°를 정확히 맞추고 모터를 이용해 일정한 속도로 편광자를 회전시키며 실험실의 조명을 끄고 측정하는 방법이 존재한다.`, 800),
  sub1("(3) 이론을 확인할 다른 실험 제안"),
  body("이 실험에서는 편광자 두 개를 사용하였다. 편광축이 서로 수직인 두 편광자 사이에 세 번째 편광자를 45° 기울여 넣으면 빛이 전혀 통과하지 않던 상태에서도 빛이 통과하는 것을 확인해볼 수 있을 것이다. 말러스의 법칙에 따르면 이때 빛의 세기는 I₀cos²45°·cos²45° = I₀/4가 된다. 또한 유리판에 빛을 비스듬히 비추어 반사된 빛이 편광되는 브루스터 각을 측정하는 실험도 진행해볼 수 있을 것이다.", 800),
  sub1("(4) 응용 가능성"),
  body("편광자를 이용하면 수면이나 도로에서 반사되어 한 방향으로 편광된 빛을 걸러낼 수 있기 때문에 편광 선글라스나 카메라의 편광 필터에 이용된다. 그리고 LCD 화면은 두 편광판 사이의 액정이 빛의 편광 방향을 바꾸는 정도를 조절하여 화소의 밝기를 바꾸는데 이는 이번 실험에서 두 편광축의 각에 따라 빛의 세기가 달라진 것과 같은 원리라고 생각한다.", 800),

  section("5. 참고 문헌"),
  body("일반물리학실험 매뉴얼, 서강대학교 물리학과"),
];

const doc = new Document({
  creator: "이건",
  title: "9주차 레포트 - 편광 실험",
  styles: { default: { document: { run: { font: FONT, size: 22 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 },
      margin: { top: 1701, right: 1440, bottom: 1440, left: 1440 } } },
    children,
  }],
});

const out = path.join(ROOT, "20241501_이건_9주차_레포트.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("wrote", out); });
