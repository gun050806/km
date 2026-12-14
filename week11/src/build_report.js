// 11주차(실험 10) 빛의 회절 및 간섭 결과 레포트 생성 스크립트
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


// ---------- 표: 조의 데이터 정리 문서와 같은 모양 (회색 머리칸, 검은 실선, 가운데 정렬) ----------
const GRAY = "D9D9D9";
const B1 = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
function gc(content, w, o = {}) {
  const lines = Array.isArray(content) && Array.isArray(content[0]) ? content : [Array.isArray(content) ? content : [content]];
  return new TableCell({
    width: { size: w, type: WidthType.DXA }, columnSpan: o.span, rowSpan: o.rows, verticalAlign: VerticalAlign.CENTER,
    borders: { top: B1, bottom: B1, left: B1, right: B1 }, margins: { top: 50, bottom: 50, left: 50, right: 50 },
    shading: o.g ? { fill: GRAY, type: ShadingType.CLEAR, color: "auto" } : undefined,
    children: lines.map((ln) => new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, children: runsOf(ln, { size: 19 }) })),
  });
}
const G = (c, w, o = {}) => gc(c, w, { ...o, g: true });
const grid = (widths, rows) => new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
  columnWidths: widths, alignment: AlignmentType.CENTER, rows: rows.map((c) => new TableRow({ children: c })) });

// ---------- 데이터 ----------
const SG = R.SINGLE, DB = R.DOUBLE, sg = R.single, db = R.double, FX = R.fixes;
const fix = (k, field, v) => FX[`${k}_${field}`] || v;
const rng = (a, d, u = "") => `${fx(Math.min(...a), d)}${u}~${fx(Math.max(...a), d)}${u}`;

// 1. 단일슬릿 표
const ws = [1750, 850, 1150, 850, 1150, 850, 1150];
const sum2 = (i) => ws[i] + ws[i + 1];
const L = ["A", "B", "C"];
const singleTable = grid(ws, [
  [G([["단일슬릿의 간격 b (mm)"]], ws[0]), ...L.flatMap((k, j) => [G(k, ws[1 + 2 * j]), gc(SG[k][0], ws[2 + 2 * j])])],
  ...[0, 1, 2, 3, 4, 5].map((i) => [
    ...(i === 0 ? [G([["일차 최대거리 x"], ["(1번째 어두운 무늬)"], ["(mm)"]], ws[0], { rows: 7 })] : []),
    ...L.flatMap((k, j) => [G(String(i + 1), ws[1 + 2 * j]), gc(SG[k][1][i], ws[2 + 2 * j])])]),
  L.flatMap((k, j) => [G("평균", ws[1 + 2 * j]), gc(SG[k][2], ws[2 + 2 * j])]),
  [G("스크린까지의 거리 D (mm)", ws[0]), gc(R.S_D, ws.slice(1).reduce((a, b) => a + b, 0), { span: 6 })],
  [G("레이저의 파장 λ (nm)", ws[0]), gc("632.8", ws.slice(1).reduce((a, b) => a + b, 0), { span: 6 })],
  ...[["sinθ 이론값", 3], ["sinθ 실험값", 4], ["오차율", 5]].map(([lab, idx]) =>
    [G(lab, ws[0]), ...L.map((k, j) => gc(SG[k][idx], sum2(1 + 2 * j), { span: 2 }))]),
]);

// 2. 이중슬릿 표
const wd = [1750, 700, 1050, 700, 1050, 700, 1050, 700, 1050];
const LD = ["A", "B", "C", "D"];
const restD = wd.slice(1).reduce((a, b) => a + b, 0);
const sumD = (j) => wd[1 + 2 * j] + wd[2 + 2 * j];
const doubleTable = grid(wd, [
  [G([["단일슬릿의"], ["간격 b (mm)"]], wd[0]), ...LD.flatMap((k, j) => [G(k, wd[1 + 2 * j], { rows: 2 }), gc(DB[k][0], wd[2 + 2 * j])])],
  [G([["두 슬릿의"], ["간격 d (mm)"]], wd[0]), ...LD.map((k, j) => gc(DB[k][1], wd[2 + 2 * j]))],
  ...[0, 1, 2, 3, 4, 5].map((i) => [
    ...(i === 0 ? [G([["일차 최대거리 x"], ["(1번째 어두운 무늬)"], ["(mm)"]], wd[0], { rows: 7 })] : []),
    ...LD.flatMap((k, j) => [G(String(i + 1), wd[1 + 2 * j]), gc(DB[k][2][i], wd[2 + 2 * j])])]),
  LD.flatMap((k, j) => [G("평균", wd[1 + 2 * j]), gc(DB[k][3], wd[2 + 2 * j])]),
  [G("스크린까지의 거리 D (mm)", wd[0]), gc(R.D_D, restD, { span: 8 })],
  [G("레이저의 파장 λ (nm)", wd[0]), gc("632.8", restD, { span: 8 })],
  [G([["전체무늬 안의"], ["세부무늬의 개수"]], wd[0]), ...LD.map((k, j) => gc(DB[k][4], sumD(j), { span: 2 }))],
  [G("d 실험값 (mm)", wd[0]), ...LD.map((k, j) => gc(DB[k][5], sumD(j), { span: 2 }))],
  [G("b 이론값 (mm)", wd[0]), ...LD.map((k, j) => gc(DB[k][6], sumD(j), { span: 2 }))],
  [G("b 실험값 (mm)", wd[0]), ...LD.map((k, j) => gc(fix(k, "b", DB[k][7]), sumD(j), { span: 2 }))],
  [G("오차율", wd[0]), ...LD.map((k, j) => gc(fix(k, "err", DB[k][8]), sumD(j), { span: 2 }))],
]);

// ---------- 수식 ----------
const sn = () => [mr("sin"), mr("θ")];
const eqS1 = eq([mr("b"), ...sn(), mr("="), mr("n"), mr("λ"), mr("   (n = 1, 2, 3, …)")], "(단일슬릿의 극소)");
const eqS2 = eq([...sn(), mr("≈"), frac([mr("x")], [mr("D")]), mr("   ⇒   "), mr("x"), mr("="), frac([mr("D"), mr("λ")], [mr("b")])], "(첫 번째 어두운 무늬, n = 1)");
const eqD1 = eq([mr("d"), ...sn(), mr("="), mr("n"), mr("λ"), mr(",    "), mr("d"), ...sn(), mr("="), mr("("), mr("n"), mr("+"), frac([mr("1")], [mr("2")]), mr(")"), mr("λ"), mr("   (n = 0, 1, 2, …)")], "(이중슬릿의 극대, 극소)");
const eqD2 = eq([mr("x"), mr("="), frac([mr("D"), mr("λ")], [mr("2"), mr("d")])], "(첫 번째 어두운 무늬, n = 0)");
const eqI = eq([mr("I"), mr("="), subm([mr("I")], [mr("max")]), pow([mr("("), mr("cos"), mr("β"), mr(")")], [mr("2")]), pow([mr("("), frac([mr("sin"), mr("α")], [mr("α")]), mr(")")], [mr("2")]),
  mr(",    "), mr("β"), mr("="), frac([mr("π"), mr("d"), ...sn()], [mr("λ")]), mr(",    "), mr("α"), mr("="), frac([mr("π"), mr("b"), ...sn()], [mr("λ")])], "(이중슬릿의 빛의 세기)");

// ---------- 본문 값 ----------
const sgV = Object.values(sg), dbV = Object.values(db);
const xDev = [...sgV.map((v) => (v.x_theo - v.x) / v.x_theo * 100), ...dbV.map((v) => (v.x_theo - v.x) / v.x_theo * 100)];
const bErrs = LD.map((k) => parseFloat(fix(k, "err", DB[k][8])));
const q = (text) => P([t(text, { bold: true })], { indent: { left: 440 }, spacing: { before: 200, after: 100 }, keepNext: true });

const children = [
  P([t("11주차 레포트", { size: 20 })]),
  ...Array(6).fill(0).map(blank),
  P([t("빛의 회절 및 간섭 실험", { size: 52, bold: true })], { alignment: AlignmentType.CENTER }),
  ...Array(10).fill(0).map(blank),
  P("과목명: 일반물리실험II"), P("담당 조교: 이승윤 조교님"), P("학번: 20241501"), P("이름: 이건"),
  new Paragraph({ children: [new PageBreak()] }),

  P([t("실험 10. 빛의 회절 및 간섭 실험", { size: 32, bold: true })], { spacing: { after: 240 } }),

  section("1. 실험 목적"),
  body("레이저와 광센서를 이용해 단일슬릿 실험과 영(Young)의 이중슬릿 실험을 수행하고 위치에 따른 빛의 세기를 측정하도록 한다. 이를 통해 빛의 파동성인 회절과 간섭 현상을 충분히 이해하도록 한다."),

  section("2. 데이터 정리"),
  tableTitle(["(1) 단일슬릿 실험"]),
  singleTable,
  below(["※ sinθ 이론값 = λ / b,   sinθ 실험값 = x / D"], true),
  ...chartFig(1, "[그림 1] 1/b에 따른 일차 최대거리 x (단일슬릿)"),
  tableTitle(["(2) 이중슬릿 실험"]),
  doubleTable,
  below(["※ d 실험값 = Dλ / (2x)   (첫 번째 어두운 무늬, d sinθ = λ/2)"]),
  below(["※ b 실험값: d/b를 정수배(6, 3)로 본 A, C, D는 2d / (세부무늬의 개수 + 1)"]),
  below(["※ b 실험값: d/b가 반정수배(12.5)인 B는 2d / 세부무늬의 개수"], true),
  ...chartFig(2, "[그림 2] 1/d에 따른 일차 최대거리 x (이중슬릿)"),
  ...chartFig(3, "[그림 3] d/b에 따른 세부무늬의 개수"),

  section("3. 결과 분석"),
  body("빛이 슬릿의 모서리에서 휘어 퍼져 나가는 현상을 회절이라고 하고 둘 이상의 파동이 겹쳐서 어떤 곳에서는 세기가 커지고 어떤 곳에서는 작아지는 현상을 간섭이라고 한다. [그림 4]와 같이 폭이 b인 단일슬릿을 지난 빛은 슬릿의 위쪽 절반과 아래쪽 절반을 지난 빛이 서로 상쇄되는 방향에서 어두운 무늬를 만들며 그 조건은 다음과 같다."),
  ...figure("manual_fig1_single.png", "[그림 4] 단일슬릿에 의한 회절현상", 5.0, 1080, 386),
  eqS1,
  body("슬릿과 스크린 사이의 거리 D가 무늬의 위치 x보다 매우 크면 sinθ ≈ x/D이므로 중앙에서 첫 번째 어두운 무늬까지의 거리는 다음과 같다."),
  eqS2,
  body("[그림 5]와 같이 간격이 d인 두 슬릿을 지난 빛은 두 경로의 차가 파장의 정수배일 때 보강간섭을 하고 반파장의 홀수배일 때 상쇄간섭을 한다. 그러므로 밝은 무늬와 어두운 무늬의 조건과 첫 번째 어두운 무늬까지의 거리는 다음과 같다."),
  ...figure("manual_fig3_double.png", "[그림 5] Young의 이중슬릿에 의한 간섭", 3.2, 662, 540),
  eqD1, eqD2,
  body("실제 슬릿은 폭 b를 가지기 때문에 이중슬릿의 무늬는 간섭무늬가 단일슬릿의 회절무늬 안에 들어 있는 모양이 되고 빛의 세기는 다음과 같다. 회절의 첫 번째 극소(b sinθ = λ) 안에 들어가는 간섭 극대(d sinθ = nλ)의 개수를 세면 d와 b의 비를 알 수 있다."),
  eqI,
  body(`먼저 [실험 1] 단일슬릿에서 슬릿 폭 b가 0.02 mm, 0.04 mm, 0.08 mm로 두 배씩 커질 때 첫 번째 어두운 무늬까지의 거리 x는 ${SG.A[2]} mm, ${SG.B[2]} mm, ${SG.C[2]} mm로 거의 절반씩 줄어들었다. [그림 1]과 같이 1/b에 대해 나타내면 측정값이 원점을 지나는 직선 위에 놓이기 때문에 x = Dλ/b에 따라 x가 슬릿 폭에 반비례함을 확인할 수 있다. 다만 sinθ 실험값은 이론값보다 ${SG.A[5]}~${SG.C[5]} 작았고 세 경우 모두 작게 나왔다. 다음으로 [실험 2] 이중슬릿에서 두 슬릿의 간격 d가 0.25 mm일 때 x는 ${DB.A[3]} mm, ${DB.C[3]} mm였고 0.50 mm일 때 ${DB.B[3]} mm, ${DB.D[3]} mm로 d가 두 배가 되면 x가 거의 절반이 되었다. 또한 [그림 2]를 보면 같은 d에서 슬릿 폭 b가 0.04 mm와 0.08 mm로 달라도 x가 거의 같기 때문에 간섭무늬의 간격은 d에 의해서만 정해지고 b와는 무관하다는 것을 알 수 있다. x로 구한 d 실험값은 ${LD.map((k) => DB[k][5] + " mm").join(", ")}로 실제 간격과 ${rng(dbV.map((v) => v.d_err), 1, "%")} 차이였다. 마지막으로 전체무늬 안의 세부무늬 개수는 d/b가 3.125, 6.25, 12.5로 커질수록 ${DB.C[4]}개, ${DB.A[4]}개, ${DB.B[4]}개로 많아졌다. 이 개수로 구한 b 실험값은 장비에 주어진 값과 ${rng(bErrs, 2, "%")} 차이였다.`),

  section("4. 질문"),
  q("(1) 레이저의 특징을 4가지로 요약하면 단색성, 지향성, 간섭성, 고출력으로 요약할 수 있다. 실제로 영(Young)의 이중슬릿 실험을 할 때는 백색광원을 사용하였고 우리가 한 실험과 달리 슬릿을 2개를 사용하였다. (백색광원-단일슬릿-이중슬릿-스크린과 같은 순이었다.) 이점에 유의해서 위의 4가지 특징 중 이번 실험과 관계가 깊은 특징이 무엇인지 생각해보자."),
  body("간섭무늬가 생기려면 두 슬릿을 지나는 빛의 위상 차이가 일정하게 유지되어야 한다. 백색광원은 여러 곳에서 위상이 제각각인 빛이 나오기 때문에 영은 백색광을 먼저 단일슬릿에 통과시켜 하나의 점에서 나온 것과 같은 빛을 만든 뒤 이중슬릿에 비추었다. 레이저는 처음부터 위상이 고른 빛을 내기 때문에 단일슬릿 없이 바로 이중슬릿에 비추어도 간섭무늬가 생긴다. 따라서 이번 실험과 가장 관계가 깊은 특징은 간섭성이라고 생각한다. 또한 백색광은 여러 파장이 섞여 있어 파장마다 무늬의 위치가 달라지지만 레이저는 한 가지 파장만 가지기 때문에 선명한 무늬를 얻을 수 있어 단색성도 이번 실험과 관계가 깊다.", 800),
  q("(2) 단일슬릿 실험에서 슬릿 폭이 좁을수록 또는 슬릿과 스크린 사이의 거리가 좁을수록 회절 무늬는 어떻게 나타나는가?"),
  body(`실험결과를 살펴보면 슬릿 폭이 0.02 mm로 가장 좁을 때 첫 번째 어두운 무늬까지의 거리가 ${SG.A[2]} mm로 가장 컸고 슬릿 폭이 넓어질수록 작아졌다. x = Dλ/b에 따르면 x는 슬릿 폭 b에 반비례하고 슬릿과 스크린 사이의 거리 D에 비례한다. 그러므로 슬릿 폭이 좁을수록 회절 무늬는 넓게 퍼져 나타나고 슬릿과 스크린 사이의 거리가 좁을수록 회절 무늬의 폭은 좁아진다.`, 800),
  q("(3) 이중슬릿 실험에서 슬릿의 폭 b과 슬릿간의 간격 d이 각각 정수배와 반정수배일 경우 무늬는 어떻게 나타나는가?"),
  body(`간섭의 n번째 극대는 d sinθ = nλ에서 생기고 회절의 첫 번째 극소는 b sinθ = λ에서 생긴다. d가 b의 정수배(d = mb)이면 m번째 간섭 극대가 회절 극소와 정확히 겹쳐 사라지기 때문에 중앙의 회절무늬 안에는 2m − 1개의 밝은 무늬가 생긴다. 반면 d가 b의 반정수배(d = (m + 1/2)b)이면 회절 극소가 두 간섭 극대의 가운데에 놓이기 때문에 사라지는 무늬 없이 2m + 1개의 밝은 무늬가 생기고 가장자리의 무늬는 어둡게 나타난다. 이번 실험의 B는 d/b = 12.5인 반정수배의 경우로 ${DB.B[4]}개의 세부무늬가 관측되어 2 × 12 + 1 = 25와 일치하였다.`, 800),
  q("(4) 간섭무늬와 회절무늬의 차이는 무엇인가?"),
  body("간섭무늬는 두 슬릿처럼 서로 떨어진 파원에서 나온 빛이 겹쳐서 생기는 무늬로 밝은 무늬들이 같은 간격으로 늘어서고 세기도 비슷하다. 회절무늬는 하나의 슬릿 안의 여러 부분을 지난 빛이 겹쳐서 생기는 무늬로 중앙의 밝은 무늬가 넓고 매우 밝으며 바깥쪽 무늬는 빠르게 어두워진다. 이중슬릿 실험에서는 두 효과가 함께 나타나 회절무늬라는 큰 무늬 안에 간섭무늬라는 작은 세부무늬가 들어 있는 모양이 된다.", 800),
  q("(5) 이중슬릿 실험에서 슬릿의 폭 b와 슬릿간의 간격 d의 비를 생각하자. d/b가 클수록 회절 무늬 안에서 나타나는 세부무늬의 개수는 증가하는가 감소하는가?"),
  body(`실험결과를 살펴보면 [그림 3]과 같이 d/b가 3.125인 C에서는 ${DB.C[4]}개, 6.25인 A와 D에서는 ${DB.A[4]}개, 12.5인 B에서는 ${DB.B[4]}개로 d/b가 클수록 세부무늬의 개수가 증가하였다. 회절의 첫 번째 극소 안에 들어가는 간섭 극대의 개수는 약 2d/b개이기 때문에 d/b가 클수록 세부무늬가 많아진다. 다만 이론적으로는 A와 D에서 ${db.A.N_theo}개의 밝은 무늬가 생기고 C에서 ${db.C.N_theo}개가 생기지만 가장 바깥쪽 무늬는 세기가 중앙의 약 ${fx(db.A.edge, 2)}%밖에 되지 않아 그래프에서 구분할 수 없었다. 그래서 측정된 개수는 d/b를 정수인 6과 3으로 볼 때의 2m − 1개인 ${DB.A[4]}개와 ${DB.C[4]}개와 같았다고 생각한다.`, 800),

  section("5. 토의"),
  sub1("(1) 실험 검토"),
  body("이번 실험에서는 레이저와 광센서를 이용해 단일슬릿과 이중슬릿을 지난 빛의 세기를 위치에 따라 측정하였다. 이를 통해 단일슬릿의 회절무늬는 슬릿 폭에 반비례하여 넓어지고 이중슬릿의 간섭무늬 간격은 두 슬릿의 간격에 반비례하며 슬릿 폭과는 무관하다는 것을 확인할 수 있었다. 그리고 d/b가 클수록 회절무늬 안의 세부무늬가 많아지는 것도 확인하였다. 측정값과 이론값 사이에 차이가 있었지만 이론에서 예상한 관계를 모두 확인할 수 있었기 때문에 실험이 잘 진행되었다고 생각한다.", 800),
  sub1("(2) 오차 분석 및 개선 방안"),
  body(`단일슬릿과 이중슬릿 모두에서 첫 번째 어두운 무늬까지의 거리 x가 이론값보다 ${rng(xDev, 1, "%")} 작게 나온 것을 보면 실험과정에서 오차가 발생한 것을 알 수 있다. 모든 경우에서 같은 방향으로 작게 나왔기 때문에 이러한 오차의 원인으로는 슬릿에서 광센서까지의 거리 D를 실제보다 길게 쟀거나 로터리 모션 센서가 광센서의 이동 거리를 실제보다 작게 기록한 것이 가장 크다고 생각한다. 또한 광센서를 손으로 움직였기 때문에 직선변환대가 흔들리거나 일정한 속도로 움직이지 못했을 수 있고 어두운 무늬의 위치를 그래프에서 직접 읽는 과정에서도 오차가 생겼을 수 있다. b 실험값의 오차율이 ${rng(bErrs, 2, "%")}로 큰 것은 x로 구한 d 실험값의 오차가 그대로 들어간 데다 A, C, D에서는 d/b가 6.25와 3.125인데 정수인 6과 3으로 보고 계산하여 약 ${fx(db.A.round_err, 2)}%가 더해졌기 때문이라고 생각한다. 실제로 C의 오차율 ${DB.C[8]}는 (1 + ${fx(db.C.d_err / 100, 4)}) × (1 + ${fx(db.C.round_err / 100, 4)}) = ${fx((1 + db.C.d_err / 100) * (1 + db.C.round_err / 100), 4)}로 d 실험값의 오차 ${fx(db.C.d_err, 2)}%와 ${fx(db.C.round_err, 2)}%를 함께 고려한 값과 같다. 오차를 개선하기 위해 D를 슬릿과 광센서의 조리개 사이에서 정확히 측정하고 광센서를 천천히 일정한 속도로 움직이며 광센서의 감도를 높여 약한 세부무늬까지 구분하는 방법이 존재한다.`, 800),
  sub1("(3) 이론을 확인할 다른 실험 제안"),
  body("이 실험에서는 빨간색 레이저 한 가지 파장만 사용하였다. 초록색처럼 파장이 다른 레이저로 같은 실험을 하면 x = Dλ/b에 따라 파장이 짧을수록 무늬의 간격이 좁아지는지 확인해볼 수 있을 것이다. 또한 슬릿과 스크린 사이의 거리 D를 바꿔가며 측정하면 x가 D에 비례하는지도 확인해볼 수 있을 것이다.", 800),
  sub1("(4) 응용 가능성"),
  body("빛의 회절과 간섭은 빛의 파장을 정밀하게 재는 회절격자나 분광기에 이용된다. 또한 머리카락처럼 아주 가는 물체에 레이저를 비추면 단일슬릿과 같은 회절무늬가 생기기 때문에 이번 실험의 식 x = Dλ/b를 이용하면 자로 재기 어려운 머리카락의 굵기를 구할 수 있다고 생각한다.", 800),

  section("6. 참고 문헌"),
  body("일반물리학실험 매뉴얼, 서강대학교 물리학과"),
];

const doc = new Document({
  creator: "이건",
  title: "11주차 레포트 - 빛의 회절 및 간섭 실험",
  styles: { default: { document: { run: { font: FONT, size: 22 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 },
      margin: { top: 1701, right: 1440, bottom: 1440, left: 1440 } } },
    children,
  }],
});

const out = path.join(ROOT, "20241501_이건_11주차_레포트.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("wrote", out); });
