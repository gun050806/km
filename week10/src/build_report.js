// 10주차(실험 9) 빛의 반사와 굴절법칙 결과 레포트 생성 스크립트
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

// ---------- 표: 조에서 정리한 표(사진)와 같은 모양 ----------
const NAVY = "1F3864", LINE = "C9D3E3", ALT = "F3F6FB", SUM = "DCE6F1";
const NB = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const ln = (size, color) => ({ style: BorderStyle.SINGLE, size, color });
function ncell(parts, w, o = {}) {
  const kind = o.kind || "body";
  const fill = kind === "head" ? NAVY : kind === "sum" ? SUM : o.alt ? ALT : undefined;
  return new TableCell({
    width: { size: w, type: WidthType.DXA }, columnSpan: o.span, verticalAlign: VerticalAlign.CENTER,
    margins: { top: 90, bottom: 90, left: 80, right: 80 },
    borders: { left: NB, right: NB, top: kind === "head" ? ln(8, NAVY) : ln(4, LINE),
      bottom: kind === "head" ? ln(8, NAVY) : o.last ? ln(12, NAVY) : ln(4, LINE) },
    shading: fill ? { fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    children: [new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true,
      children: runsOf(typeof parts === "string" ? [parts] : parts,
        { size: 19, bold: kind !== "body" || !!o.bold, color: kind === "head" ? "FFFFFF" : undefined }) })],
  });
}
function photoTable(widths, head, rows, sum) {
  const total = widths.reduce((a, b) => a + b, 0);
  const trs = [new TableRow({ tableHeader: true, children: head.map((h, k) => ncell(h, widths[k], { kind: "head" })) })];
  rows.forEach((r, i) => trs.push(new TableRow({ children: r.map((v, k) => ncell(v, widths[k], { alt: i % 2 === 1, last: !sum && i === rows.length - 1 })) })));
  if (sum) {
    const cells = [];
    if (sum.span) cells.push(ncell(sum.label, widths.slice(0, sum.span).reduce((a, b) => a + b, 0), { kind: "sum", span: sum.span, last: true }));
    sum.values.forEach((v, k) => cells.push(ncell(v, widths[(sum.span || 0) + k], { kind: "sum", last: true })));
    trs.push(new TableRow({ children: cells }));
  }
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths, alignment: AlignmentType.CENTER, rows: trs,
    borders: { top: NB, bottom: NB, left: NB, right: NB, insideHorizontal: NB, insideVertical: NB } });
}
const tcap = (parts) => P(runsOf(parts, { bold: true, size: 20 }), { alignment: AlignmentType.CENTER, spacing: { before: 200, after: 80 }, keepNext: true });

// ---------- 데이터 ----------
const pct = (x) => fx(x, 2);
const T1 = R.T1, T2 = R.T2, T3 = R.T3, LAT = R.lat, RF = R.refl, SN = R.snell;
const slope0 = SN.x.reduce((s, x, i) => s + x * SN.y[i], 0) / SN.x.reduce((s, x) => s + x * x, 0);
const nA = R.nA, nB = R.nB, nC = R.nC;
const dB = Math.abs(nB - nA) / nA * 100, dC = Math.abs(nC - nA) / nA * 100;
const maxRefl = Math.max(...RF.map((r) => Math.abs(r.diff)));
const latErr = LAT.map((l) => l.err);

const table1 = photoTable([2130, 2130, 2130, 2130], ["입사각 (°)", "반사각 (°)", "굴절각 (°)", "굴절률"],
  T1, { label: "평균 굴절률", span: 3, values: [R.T1_AVG] });
const table2 = photoTable([2840, 2840, 2840], ["횟수", "임계각 (°)", "굴절률 (식 (3))"],
  T2, { values: ["평균", ...R.T2_AVG] });
const table3 = photoTable([1460, 1300, 1300, 1700, 1500, 1260],
  [["입사각 θ", ["1"], " (°)"], ["d", ["1"], " (cm)"], ["d", ["2"], " (cm)"], ["횡적변위 |d", ["2"], " − d", ["1"], "| (cm)"], ["굴절각 θ", ["2"], " (°)"], "굴절률"],
  T3, { label: "평균 굴절률", span: 5, values: [R.T3_AVG] });

// ---------- 수식 ----------
const th = (k) => subm([mr("θ")], [mr(k)]);
const sinA = (k) => [mr("sin"), th(k)];
const eq1 = eq([th("1"), mr("="), subm([mr("θ′")], [mr("1")])], "(1)  반사의 법칙");
const eq2 = eq([frac(sinA("1"), sinA("2")), mr("="), frac([subm([mr("n")], [mr("2")])], [subm([mr("n")], [mr("1")])]), mr("="), subm([mr("n")], [mr("21")])], "(2)  굴절의 법칙");
const eq3 = eq([mr("sin"), th("c"), mr("="), frac([mr("1")], [mr("n")])], "(3)  임계각");
const eq4 = eq([mr("d"), mr("="), mr("a"), frac([mr("sin"), mr("("), th("1"), mr("−"), th("2"), mr(")")], [mr("cos"), th("2")])], "(4)  횡적변위");
const eq5 = eq([th("2"), mr("="), pow([mr("tan")], [mr("−1")]), mr("("), frac([mr("a"), mr("sin"), th("1"), mr("−"), mr("d")], [mr("a"), mr("cos"), th("1")]), mr(")")], "(5)  굴절각");

// ---------- 본문 ----------
const children = [
  P([t("10주차 레포트", { size: 20 })]),
  ...Array(6).fill(0).map(blank),
  P([t("빛의 반사와 굴절 실험", { size: 52, bold: true })], { alignment: AlignmentType.CENTER }),
  ...Array(10).fill(0).map(blank),
  P("과목명: 일반물리실험II"), P("담당 조교: 이승윤 조교님"), P("학번: 20241501"), P("이름: 이건"),
  new Paragraph({ children: [new PageBreak()] }),

  P([t("실험 9. 빛의 반사와 굴절법칙", { size: 32, bold: true })], { spacing: { after: 240 } }),

  section("1. 실험 목적"),
  body("레이저 광선을 추적하여 두 매질의 경계면에서 일어나는 반사와 굴절을 측정하도록 한다. 이를 통해 반사의 법칙과 굴절의 법칙을 확인하고 임계각과 횡적변위를 이용해 아크릴의 굴절률을 구하여 빛의 반사와 굴절에 대해 충분히 이해하도록 한다."),

  section("2. 데이터 정리"),
  tableTitle(["(1) 평면판에 대한 광선의 경로 측정 실험"]),
  tcap(["표 1. 입사각에 따른 반사각, 굴절각, 굴절률 (아크릴 반원)"]),
  table1,
  below(["※ 굴절률은 식 (2)에서 n = sinθ", ["1"], " / sinθ", ["2"], "로 계산했다."], true),
  ...chartFig(1, "[그림 1] sinθ₂에 따른 sinθ₁"),
  tableTitle(["(2) 임계각 측정 실험"]),
  tcap(["표 2. 임계각과 굴절률"]),
  table2,
  below(["※ 임계각에서 굴절각이 90°이므로 n = 1 / sinθ", ["c"], "로 계산했다."], true),
  tableTitle(["(3) 횡적변위 측정 실험"]),
  tcap(["표 3. 입사각에 따른 횡적변위와 굴절률 (매질의 두께 a = 2.5 cm)"]),
  table3,
  below(["※ d", ["1"], ": 입사각 0°일 때 빛의 세기가 최대인 광센서 위치"]),
  below(["※ d", ["2"], ": 아크릴을 θ", ["1"], "만큼 돌렸을 때 빛의 세기가 최대인 광센서 위치"]),
  below(["※ 굴절각은 식 (5)로 구하고 굴절률은 n = sinθ", ["1"], " / sinθ", ["2"], "로 구했다."], true),
  ...chartFig(2, "[그림 2] 입사각에 따른 횡적변위"),

  section("3. 결과 분석"),
  body("[그림 3]과 같이 빛이 두 매질의 경계면에 도달하면 일부는 반사되어 처음 매질로 되돌아가고 나머지는 굴절되어 두 번째 매질로 들어간다. 이때 입사각 θ₁과 반사각 θ₁′, 굴절각 θ₂ 사이에는 다음과 같은 반사의 법칙과 굴절의 법칙(스넬의 법칙)이 성립한다."),
  ...figure("manual_fig1_refraction.png", "[그림 3] 입사광선, 반사광선 및 굴절광선", 3.0, 729, 444),
  eq1, eq2,
  body("빛이 아크릴처럼 굴절률이 큰 매질에서 공기처럼 굴절률이 작은 매질로 나갈 때 입사각을 키우면 굴절각이 90°가 되는 순간이 생기는데 이때의 입사각을 임계각 θc라고 한다. 입사각이 임계각보다 크면 빛이 모두 반사되는 전반사가 일어나며 식 (2)에서 θ₂ = 90°로 두면 다음과 같다."),
  eq3,
  body("또한 [그림 4]와 같이 두께가 a이고 양쪽 면이 평행한 매질을 빛이 지나가면 나가는 빛은 들어온 빛과 평행하지만 옆으로 d만큼 밀려나는데 이를 횡적변위라고 한다. 횡적변위를 측정하면 식 (4)를 θ₂에 대해 정리한 식 (5)로 굴절각을 구할 수 있다."),
  ...figure("manual_fig4_lateral.png", "[그림 4] 평행한 매질을 지나는 빛의 횡적변위", 3.0, 743, 460),
  eq4, eq5,
  body(`먼저 [실험 1]에서 반사각은 입사각 30°, 40°, 50°, 60°에 대해 ${T1.map((r) => r[1] + "°").join(", ")}로 입사각과 ${fx(maxRefl, 1)}° 이내로 같게 나와 반사의 법칙이 성립함을 확인할 수 있다. 굴절각으로 구한 아크릴의 굴절률은 ${fx(Math.min(...R.n1), 3)}~${fx(Math.max(...R.n1), 3)}였고 평균은 ${R.T1_AVG}였다. [그림 1]과 같이 sinθ₂를 가로축으로 sinθ₁을 세로축으로 나타내면 측정값이 원점을 지나는 직선 위에 놓였고 그 기울기 ${fx(slope0, 3)}가 아크릴의 굴절률에 해당하기 때문에 입사각과 굴절각의 사인값의 비가 일정하다는 스넬의 법칙이 성립함을 알 수 있다. 다음으로 [실험 2]에서 측정한 임계각은 ${T2[0][1]}°~${T2[1][1]}°로 평균 ${R.T2_AVG[0]}°였고 이로부터 구한 굴절률은 ${R.T2_AVG[1]}로 [실험 1]의 ${R.T1_AVG}와 ${fx(dB, 1)}% 차이였다. 마지막으로 [실험 3]에서 측정한 횡적변위는 입사각이 20°에서 50°로 커질수록 ${T3[0][3]} cm에서 ${T3[3][3]} cm로 커졌고 [그림 2]와 같이 [실험 1]의 굴절률 ${fx(nA, 3)}으로 구한 이론값과 ${fx(Math.min(...latErr), 1)}~${fx(Math.max(...latErr), 1)}%의 차이로 잘 맞았다. 횡적변위로 구한 굴절률의 평균은 ${R.T3_AVG}였다. 세 실험에서 구한 아크릴의 굴절률은 ${R.T1_AVG}, ${R.T2_AVG[1]}, ${R.T3_AVG}로 서로 ${fx(Math.max(dB, dC) + 0.05, 1)}% 이내로 일치하였으며 일반적으로 알려진 아크릴의 굴절률 약 1.49와도 가까웠다.`),

  section("4. 토의"),
  sub1("(1) 실험 검토"),
  body(`이번 실험에서는 아크릴 반원과 직사각형 아크릴에 레이저를 비추어 반사각과 굴절각, 임계각, 횡적변위를 측정하였다. 이를 통해 반사각이 입사각과 같다는 반사의 법칙과 입사각과 굴절각의 사인값의 비가 일정하다는 스넬의 법칙을 확인할 수 있었다. 그리고 굴절각과 임계각, 횡적변위의 세 가지 방법으로 구한 아크릴의 굴절률이 ${R.T1_AVG}~${R.T3_AVG}로 서로 잘 맞았기 때문에 실험이 잘 진행되었다고 생각한다.`, 800),
  sub1("(2) 오차 분석 및 개선 방안"),
  body(`[실험 1]에서 반사각이 입사각과 최대 ${fx(maxRefl, 1)}° 다르고 실험마다 구한 굴절률이 조금씩 다른 것을 보면 실험과정에서 오차가 발생한 것을 알 수 있다. 이러한 오차의 원인으로는 아크릴 반원의 중심과 회전판의 중심이 정확히 일치하지 않아 빛이 반원의 곡면에서 한 번 더 굴절되었을 가능성이 가장 크다고 생각한다. 또한 회전판의 실제 회전각을 회전 모션 센서의 값으로 환산하는 과정과 빛의 세기가 가장 큰 각도를 그래프에서 읽는 과정에서도 오차가 생겼을 수 있다. [실험 2]에서는 굴절광이 표면을 따라 나오는 순간을 눈으로 판단했기 때문에 측정할 때마다 임계각이 최대 0.5° 달라졌다고 생각한다. [실험 3]에서는 횡적변위가 ${T3[0][3]}~${T3[3][3]} cm로 작아서 광센서 위치를 읽을 때의 작은 차이도 굴절각에 크게 영향을 주었고 그래서 굴절률이 ${T3[0][5]}~${T3[2][5]}로 다른 실험보다 넓게 퍼졌다고 생각한다. 오차를 개선하기 위해 아크릴의 중심을 회전판의 중심에 정확히 맞추고 같은 각도에서 여러 번 측정해 평균을 구하며 더 두꺼운 매질을 사용해 횡적변위를 크게 만드는 방법이 존재한다.`, 800),
  sub1("(3) 이론을 확인할 다른 실험 제안"),
  body("이 실험에서는 아크릴 한 가지 매질만 사용하였다. 유리나 물을 담은 투명한 용기처럼 다른 매질로 같은 실험을 하면 매질에 따라 굴절률과 임계각이 어떻게 달라지는지 비교해볼 수 있을 것이다. 또한 빨간색 레이저 대신 다른 색의 레이저를 사용하면 빛의 파장에 따라 굴절률이 달라지는 분산 현상을 확인해볼 수 있을 것이다.", 800),
  sub1("(4) 응용 가능성"),
  body("전반사를 이용하면 빛을 거의 잃지 않고 멀리 보낼 수 있기 때문에 광섬유를 이용한 통신이나 내시경에 쓰인다. 그리고 쌍안경 안의 프리즘처럼 전반사로 빛의 방향을 바꾸는 장치나 굴절을 이용해 빛을 모으는 안경과 카메라 렌즈도 이번 실험에서 확인한 법칙을 이용해 만들 수 있다고 생각한다.", 800),

  section("5. 참고 문헌"),
  body("일반물리학실험 매뉴얼, 서강대학교 물리학과"),
];

const doc = new Document({
  creator: "이건",
  title: "10주차 레포트 - 빛의 반사와 굴절 실험",
  styles: { default: { document: { run: { font: FONT, size: 22 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 },
      margin: { top: 1701, right: 1440, bottom: 1440, left: 1440 } } },
    children,
  }],
});

const out = path.join(ROOT, "20241501_이건_10주차_레포트.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("wrote", out); });
