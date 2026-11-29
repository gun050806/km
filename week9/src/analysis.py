"""9주차(실험 8) 편광: 엑셀 측정값 정리 + 말러스 법칙 분석 -> results.json"""
import json, math, sys
from pathlib import Path
import numpy as np, openpyxl

ROOT = Path(__file__).resolve().parents[1]
XLSX = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "src" / "data.xlsx"
ws = openpyxl.load_workbook(XLSX, data_only=True)["각도-빛세기"]
pts = [(float(a), float(b)) for a, b in ws.iter_rows(min_row=2, max_col=2, values_only=True) if a is not None]
th = np.array([p[0] for p in pts]); I = np.array([p[1] for p in pts])
c2 = np.cos(np.radians(th)) ** 2

# 1) cos²θ - I 직선 맞춤 (I = a·cos²θ + b)
a, b = np.polyfit(c2, I, 1)
r2 = 1 - ((I - (a * c2 + b)) ** 2).sum() / ((I - I.mean()) ** 2).sum()
# 2) 각도 원점 어긋남 δ 를 고려한 맞춤 I = I0·cos²(θ−δ) + Ib (격자 탐색)
best = None
for d in np.arange(-10, 10.001, 0.05):
    x = np.cos(np.radians(th - d)) ** 2
    A, B = np.polyfit(x, I, 1)
    sse = ((I - (A * x + B)) ** 2).sum()
    if best is None or sse < best[0]: best = (sse, d, A, B)
_, dlt, A2, B2 = best
x2 = np.cos(np.radians(th - dlt)) ** 2
r2b = 1 - ((I - (A2 * x2 + B2)) ** 2).sum() / ((I - I.mean()) ** 2).sum()

# 3) 최대·최소 지점 (90° 구간별)
ext = []
for k in range(0, 9):
    center = 90 * k
    m = (th > center - 45) & (th <= center + 45)
    if not m.any(): continue
    if k % 2 == 0:
        j = np.argmax(np.where(m, I, -1)); kind = "최대"
    else:
        j = np.argmin(np.where(m, I, 1e9)); kind = "최소"
    ext.append(dict(kind=kind, ideal=center, th=float(th[j]), I=float(I[j])))

I0 = float(np.mean([e["I"] for e in ext if e["kind"] == "최대"]))
Imin = float(np.mean([e["I"] for e in ext if e["kind"] == "최소"]))
dups = int(len(th) - len(np.unique(np.round(th, 6))))
out = dict(n=len(pts), th=th.round(4).tolist(), I=I.tolist(), c2=c2.round(5).tolist(),
           fit=dict(a=a, b=b, r2=r2), fit_shift=dict(delta=dlt, I0=A2, Ib=B2, r2=r2b),
           ext=ext, I0=I0, Imin=Imin, dups=dups, th_max=float(th.max()))
(ROOT / "src" / "results.json").write_text(json.dumps(out, indent=1, ensure_ascii=False))
print(f"n={len(pts)}  θ 범위 0~{th.max():.1f}°  같은 각도 반복 {dups}개")
print(f"cos²θ 직선: I = {a:.3f}·cos²θ + {b:.3f}   R² = {r2:.4f}")
print(f"원점 보정: δ = {dlt:.2f}°, I0 = {A2:.2f}, Ib = {B2:.2f}, R² = {r2b:.4f}")
for e in ext: print(e)
print("평균 최대", round(I0, 2), "평균 최소", round(Imin, 2))
