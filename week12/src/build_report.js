// 12주차(실험 11) 회절격자의 격자상수 측정 결과 레포트 생성 스크립트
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



// ---------- 표: 조의 데이터 시트와 같은 모양 (음영 없음, 바깥 굵은 선, 안쪽 얇은 선, 가운데 정렬) ----------
const THICK = { style: BorderStyle.SINGLE, size: 12, color: "000000" };
const THIN = { style: BorderStyle.SINGLE, size: 6, color: "000000" };
const NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
function dc(content, w, o = {}) {
  const parts = Array.isArray(content) ? content : [content];
  return new TableCell({
    width: { size: w, type: WidthType.DXA }, columnSpan: o.span, verticalAlign: VerticalAlign.CENTER,
    margins: { top: 80, bottom: 80, left: 60, right: 60 },
    borders: o.borders,
    children: [new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, children: runsOf(parts, { size: 20 }) })],
  });
}
const sheetTable = (widths, rows) => new Table({
  width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, alignment: AlignmentType.CENTER,
  borders: { top: THICK, bottom: THICK, left: THICK, right: THICK, insideHorizontal: THIN, insideVertical: THIN },
  rows: rows.map((c) => new TableRow({ children: c })),
});
const capL = (parts) => P(runsOf(parts, { size: 20 }), { spacing: { before: 200, after: 80 }, keepNext: true });

// ---------- 데이터 ----------
const T1 = R.T1, T2 = R.T2;
const W = [2500, 2175, 2175, 2176];
const L2 = W[0] + W[1], R2 = W[2] + W[3];
const orders = [dc("회절차수", W[0]), dc("1 차 (m=1)", W[1]), dc("2 차 (m=2)", W[2]), dc("3 차 (m=3)", W[3])];
const rowOf = (label, vals) => [dc(label, W[0]), ...vals.map((v, i) => dc(v, W[i + 1]))];
const table1 = sheetTable(W, [
  [dc("mm 당 격자수 (n)", W[0]), dc(T1.n, W[1]), dc("격자상수 (1mm/n)", W[2]), dc(T1.d, W[3])],
  orders,
  rowOf(["θ′", ["m"], " (°)"], T1.th_p), rowOf(["θ", ["m"], " (°)"], T1.th),
  rowOf(["2Φ", ["m"], " = θ", ["m"], " - θ′", ["m"], " (°)"], T1.two), rowOf(["Φ", ["m"], " (°)"], T1.phi),
  rowOf(["λ", ["m"], " [mm]"], T1.lam),
  [dc(["광원의 파장 : λ=(λ", ["1"], "+λ", ["2"], "+λ", ["3"], ")/3  [μm]"], L2, { span: 2 }), dc(T1.lam_avg, R2, { span: 2 })],
]);
const table2 = sheetTable(W, [
  [dc("광원의 파장 [mm]", W[0], { borders: { top: THICK, left: THICK, bottom: THICK, right: THIN } }),
   dc(T2.lam, W[1], { borders: { top: THICK, bottom: THICK, left: THIN, right: THICK } }),
   dc("", R2, { span: 2, borders: { top: NONE, right: NONE, left: THICK, bottom: THICK } })],
  orders.map((c, i) => dc(i === 0 ? "회절차수" : `${i} 차 (m=${i})`, W[i])),
  rowOf(["θ′", ["m"], " (°)"], T2.th_p), rowOf(["θ", ["m"], " (°)"], T2.th),
  rowOf(["2Φ", ["m"], " = θ", ["m"], " - θ′", ["m"], " (°)"], T2.two), rowOf(["Φ", ["m"], " (°)"], T2.phi),
  rowOf("n [개/mm]", T2.n),
  [dc(["격자수 : n=(n", ["1"], "+n", ["2"], "+n", ["3"], ")/3"], L2, { span: 2 }), dc(T2.n_avg, R2, { span: 2 })],
]);

// 차트에서 쓰는 값
const s1 = R.sin1, s2 = R.sin2;
const slope1 = (1 * s1[0] + 2 * s1[1]) / 5, lamFit = slope1 / Number(T1.n) * 1000;     // μm
const slope2 = (1 * s2[0] + 2 * s2[1] + 3 * s2[2]) / 14, nFit = slope2 / Number(T2.lam);
const lam = R.lams.map((v) => v * 1000);  // μm
const off = [...R.offset1, ...R.offset2];
const nDiff635 = (R.n2_avg_635 - 300) / 300 * 100;
const LAM0 = 680, N0 = 300;  // 주어진 값: 광원의 파장 680 nm, 미지격자 300개/mm
const lamErr = lam.map((v) => (v * 1000 - LAM0) / LAM0 * 100);
const avgErr = (LAM0 - Number(T1.lam_avg) * 1000) / LAM0 * 100;
const nErr = (N0 - Number(T2.n_avg)) / N0 * 100;
const sgn = (x) => (x >= 0 ? "+" : "−") + fx(Math.abs(x), 2) + "%";

// ---------- 수식 ----------
const Phs = (k) => subm([mr("Φ")], [mr(k)]);
const eq1 = eq([mr("Δ"), mr("="), mr("d"), mr("sin"), mr("Φ"), mr("="), mr("m"), mr("λ"), mr("   (m = 0, 1, 2, …),    "), mr("d"), mr("="), frac([mr("1")], [mr("n")])], "(회절격자의 극대 조건)");
const eq2 = eq([Phs("m"), mr("="), frac([subm([mr("θ")], [mr("m")]), mr("−"), subm([mr("θ′")], [mr("m")])], [mr("2")])], "(회절각)");
const eq3 = eq([subm([mr("λ")], [mr("m")]), mr("="), frac([mr("sin"), Phs("m")], [mr("m"), mr("n")]), mr(",    "), subm([mr("n")], [mr("m")]), mr("="), frac([mr("sin"), Phs("m")], [mr("m"), mr("λ")])], "(파장과 격자수)");

const q = (text) => P([t(text, { bold: true })], { indent: { left: 440 }, spacing: { before: 200, after: 100 }, keepNext: true });

const children = [
  P([t("12주차 레포트", { size: 20 })]),
  ...Array(6).fill(0).map(blank),
  P([t("회절격자의 격자상수 측정 실험", { size: 52, bold: true })], { alignment: AlignmentType.CENTER }),
  ...Array(10).fill(0).map(blank),
  P("과목명: 일반물리실험II"), P("담당 조교: 이승윤 조교님"), P("학번: 20241501"), P("이름: 이건"),
  new Paragraph({ children: [new PageBreak()] }),

  P([t("실험 11. 회절격자의 격자상수 측정", { size: 32, bold: true })], { spacing: { after: 240 } }),

  section("1. 실험 목적"),
  body("격자상수를 알고 있는 회절격자를 이용하여 레이저의 파장을 측정하고 이 레이저를 사용하여 미지의 회절격자의 격자상수를 측정하도록 한다. 이를 통해 회절격자에 의한 빛의 회절 현상을 충분히 이해하도록 한다."),

  section("2. 데이터 정리"),
  capL(["표.1 광원의 파장 측정실험  (참조: θ′", ["m"], " 과 θ", ["m"], " 은 서로 다른 방향의 회절각을 나타냄)"]),
  table1,
  below(["※ λ", ["m"], " = sinΦ", ["m"], " / (m·n)"], true),
  ...chartFig(1, "[그림 1] 회절차수 m에 따른 sinΦm (격자수 600개/mm)"),
  capL(["표.2 미지격자의 격자상수 측정실험"]),
  table2,
  below(["※ n = sinΦ", ["m"], " / (m·λ)"]),
  below(["※ 광원의 파장은 주어진 값인 680 nm(0.000680 mm)를 사용하였다."], true),
  ...chartFig(2, "[그림 2] 회절차수 m에 따른 sinΦm (미지격자)"),

  section("3. 결과 분석"),
  body("[그림 3]과 같이 같은 간격 d로 수많은 슬릿이 배열된 회절격자에 파장이 λ인 평행광선이 수직으로 들어오면 이웃한 슬릿을 지난 빛 사이에 Δ = d sinΦ의 광로차가 생긴다. 이 광로차가 파장의 정수배가 되는 방향에서는 모든 슬릿을 지난 빛이 보강간섭을 하여 밝은 회절광이 생기며 그 조건은 다음과 같다. 여기서 d는 격자상수로 1 mm당 격자수 n의 역수이고 m은 회절광의 차수이다."),
  ...figure("manual_fig1_grating.png", "[그림 3] 회절격자에 의한 회절", 3.2, 721, 535),
  eq1,
  body("회전판의 0점이 0차 회절광의 방향과 조금 어긋나 있을 수 있기 때문에 이번 실험에서는 양쪽 방향의 회절각 θm과 θ′m을 모두 측정하고 그 차의 절반을 회절각 Φm으로 사용하였다. 그러므로 격자수 n을 알면 회절각으로 광원의 파장을 구할 수 있고 파장을 알면 반대로 격자수를 구할 수 있다."),
  eq2, eq3,
  body(`먼저 [실험 1]에서 격자수가 600개/mm인 회절격자로 구한 파장은 1차에서 ${fx(lam[0], 3)} μm, 2차에서 ${fx(lam[1], 3)} μm로 주어진 파장 680 nm와 각각 ${sgn(lamErr[0])}, ${sgn(lamErr[1])} 차이밖에 나지 않았다. [그림 1]과 같이 1차와 2차의 sinΦm은 원점을 지나는 직선 위에 놓였고 그 기울기 nλ로 구한 파장은 ${fx(lamFit, 3)} μm였다. 그러나 3차 회절각 ${T1.phi[2]}°로 구한 파장은 ${fx(lam[2], 3)} μm로 다른 두 값과 크게 달랐고 이 때문에 세 차수의 평균 ${T1.lam_avg} μm는 680 nm와 ${fx(avgErr, 1)}% 차이가 났다. 회절격자의 식에서 sinΦm은 1을 넘을 수 없기 때문에 이 격자에서 3차 회절광이 생기려면 파장이 1/(3n) = ${fx(R.lam_max3 * 1000, 3)} μm보다 짧아야 한다. 파장이 680 nm이면 3차에 필요한 sinΦ₃가 ${fx(3 * Number(T1.n) * LAM0 * 1e-6, 2)}로 1보다 크기 때문에 이론적으로는 2차까지만 회절광이 생기고 그래서 3차 값으로 구한 파장은 차이가 클 수밖에 없었다고 생각한다. 다음으로 [실험 2]에서 파장 680 nm로 구한 미지격자의 격자수는 ${T2.n.map((v) => v + "개/mm").join(", ")}로 세 차수의 차이가 ${fx(R.n_spread, 2)}% 이내였고 평균은 ${T2.n_avg}개/mm로 실제 격자수 300개/mm와 ${fx(nErr, 2)}% 차이였다. [그림 2]와 같이 sinΦm이 회절차수 m에 정비례하는 직선 위에 놓이므로 d sinΦ = mλ의 관계가 성립함을 확인할 수 있다. 만약 세 차수의 평균인 ${T1.lam_avg} μm를 파장으로 사용했다면 격자수는 ${fx(R.n2_avg_635, 2)}개/mm로 300개/mm와 ${fx(nDiff635, 1)}% 차이가 났을 것이다.`),

  section("4. 질문"),
  q("1) 광센서 앞에 슬릿을 설치해 측정해야 하는 이유는 무엇인가?"),
  body("광센서 앞에 슬릿을 두면 센서에 들어오는 빛의 범위가 좁아져 특정한 각도로 오는 빛만 측정하게 된다. 슬릿이 없으면 센서의 넓은 면 전체로 빛이 들어오기 때문에 회절광의 세기가 넓은 각도 범위에 걸쳐 측정되어 세기가 최대인 각도를 정확히 찾기 어렵다. 따라서 슬릿은 회절각을 정밀하게 측정하기 위해 필요하며 실험실의 조명처럼 다른 방향에서 오는 빛을 막아주는 역할도 한다고 생각한다.", 800),
  q("2) 우리 실험은 Laser Diode을 통해 단일 파장을 지닌 빛(단색광)을 이용했다. 그러나 일반적으로 우리가 보는 빛은 대부분 여러가지 파장을 지닌 빛이 섞여있는 백색광이다. 만약 이러한 백색 램프를 광원으로 사용한다면 실험에 추가 되어야 할 장비는 무엇인가? 그리고 어떻게 설치할 것인가?"),
  body("백색광은 여러 파장의 빛이 섞여 있고 램프에서 나오는 빛은 모든 방향으로 퍼지기 때문에 그대로는 회절격자에 평행광선으로 들어가지 않는다. 그러므로 램프 앞에 좁은 슬릿을 두고 그 슬릿이 볼록렌즈의 초점에 오도록 렌즈를 설치하여 평행광선을 만들어야 한다. 또한 한 가지 파장만 측정하려면 렌즈와 회절격자 사이에 색 필터를 두어 원하는 파장의 빛만 통과시키면 된다. 필터를 두지 않으면 회절격자가 파장마다 다른 각도로 빛을 나누어 무지개 모양의 스펙트럼이 생기는데 이를 이용하면 각 색의 파장을 측정할 수도 있다.", 800),
  q("3) 만약 격자상수가 광원의 파장 λm 보다 작다면 어떤 현상이 벌어질까?"),
  body(`d sinΦ = mλ에서 sinΦ = mλ/d이므로 격자상수 d가 파장 λ보다 작으면 m = 1일 때부터 sinΦ가 1보다 커져야 한다. sin 값은 1을 넘을 수 없기 때문에 0차를 제외한 회절광이 생기지 않고 빛은 격자를 그대로 통과하는 방향으로만 나간다. 이번 [실험 1]에서도 격자상수와 파장의 비 d/λ가 약 ${fx(1 / (Number(T1.n) * LAM0 * 1e-6), 2)}이기 때문에 이론적으로는 2차까지만 회절광이 생긴다.`, 800),
  q("4) 격자상수가 일반적인 원자크기 정도 되는 격자구조를 회절을 통해 관찰하려면 어떠한 광원이 필요할까?"),
  body("원자 사이의 간격은 약 0.1 nm 정도이기 때문에 회절이 일어나려면 파장이 이와 비슷하게 짧은 빛이 필요하다. 가시광선의 파장은 400~700 nm로 원자 간격보다 수천 배 길어서 질문 3)처럼 원자 크기의 격자에서는 회절광이 생기지 않는다. 따라서 파장이 0.1 nm 정도인 X선을 사용해야 하며 같은 정도의 드브로이 파장을 가지는 전자선이나 중성자선을 사용할 수도 있다. 실제로 X선 회절은 결정 속 원자의 배열을 알아내는 데 사용된다.", 800),

  section("5. 토의"),
  sub1("(1) 실험 검토"),
  body(`이번 실험에서는 격자수를 알고 있는 회절격자로 레이저의 파장을 구하고 그 파장으로 미지격자의 격자수를 구하였다. 1차와 2차 회절광으로 구한 파장은 680 nm와 1% 이내로 일치하였고 미지격자의 격자수도 세 차수에서 ${fx(R.n_spread, 2)}% 이내로 일치하여 d sinΦ = mλ의 관계를 확인할 수 있었다. 다만 [실험 1]의 3차 회절각으로 구한 파장은 다른 차수와 차이가 컸지만 1차와 2차의 파장과 미지격자의 격자수는 주어진 값과 1% 이내로 잘 맞았기 때문에 실험이 잘 진행되었다고 생각한다.`, 800),
  sub1("(2) 오차 분석 및 개선 방안"),
  body(`[실험 1]에서 세 차수로 구한 파장의 평균이 680 nm와 ${fx(avgErr, 1)}% 차이가 나고 미지격자의 격자수도 300개/mm와 ${fx(nErr, 2)}% 차이가 난 것을 보면 실험과정에서 오차가 발생한 것을 알 수 있다. 이러한 오차의 원인으로는 격자수가 600개/mm인 격자에서는 이론적으로 3차 회절광이 생길 수 없을 만큼 큰 80° 부근의 각도가 3차 회절각으로 사용되어 3차 파장이 크게 작아진 것이 가장 크다고 생각한다. 또한 양쪽 회절각의 평균이 ${fx(Math.min(...off), 2)}°~${fx(Math.max(...off), 2)}°로 0이 아니었는데 이는 회전판의 0점이 0차 회절광의 방향과 조금 어긋나 있었기 때문이라고 생각한다. 다만 양쪽 회절각의 차를 이용해 Φm을 구했기 때문에 이 어긋남은 결과에 거의 영향을 주지 않았다. 그리고 회절광의 세기가 가장 큰 각도를 그래프에서 직접 읽는 과정에서도 작은 오차가 생겼을 수 있다. 오차를 개선하기 위해 측정 전에 d sinΦ = mλ로 각 차수가 나타날 수 있는지와 그 각도를 미리 계산해 두고 그 근처에서 회절광을 찾으며 실험실의 조명을 끄고 슬릿의 폭을 줄여 측정하는 방법이 존재한다.`, 800),
  sub1("(3) 이론을 확인할 다른 실험 제안"),
  body("이 실험에서는 한 가지 파장의 레이저만 사용하였다. 초록색처럼 파장이 다른 레이저를 같은 회절격자에 비추면 파장에 따라 회절각이 어떻게 달라지는지 확인해볼 수 있을 것이다. 또한 CD나 DVD의 표면에는 일정한 간격의 홈이 있어 반사형 회절격자처럼 작용하기 때문에 레이저를 비추어 회절각을 측정하면 홈 사이의 간격을 구해볼 수 있을 것이다.", 800),
  sub1("(4) 응용 가능성"),
  body("회절격자는 파장에 따라 빛을 다른 각도로 나누기 때문에 빛의 파장과 성분을 분석하는 분광기에 이용된다. 이를 이용하면 별빛을 분석해 별을 이루는 원소를 알아낼 수 있다. 또한 광통신에서 여러 파장의 빛을 나누거나 합치는 장치에도 이용될 수 있다고 생각한다.", 800),

  section("6. 참고 문헌"),
  body("일반물리학실험 매뉴얼, 서강대학교 물리학과"),
];

const doc = new Document({
  creator: "이건",
  title: "12주차 레포트 - 회절격자의 격자상수 측정 실험",
  styles: { default: { document: { run: { font: FONT, size: 22 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 },
      margin: { top: 1701, right: 1440, bottom: 1440, left: 1440 } } },
    children,
  }],
});

const out = path.join(ROOT, "20241501_이건_12주차_레포트.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("wrote", out); });
