"""10주차(실험 9) 빛의 반사와 굴절: 사진의 표를 정리하고 계산으로 검증 -> results.json"""
import json, math
from pathlib import Path
import numpy as np

ROOT = Path(__file__).resolve().parents[1]
sd = lambda x: math.sin(math.radians(x))
# 표 1 (사진 그대로): 입사각, 반사각, 굴절각, 굴절률
T1 = [("30", "29.4", "19.4", "1.505"), ("40", "40.6", "25.8", "1.477"),
      ("50", "50.8", "31.2", "1.479"), ("60", "59.3", "36.1", "1.470")]
T1_AVG = "1.483"
# 표 2: 횟수, 임계각, 굴절률
T2 = [("1", "41.8", "1.500"), ("2", "42.3", "1.486"), ("3", "41.9", "1.497")]
T2_AVG = ("42.0", "1.495")
# 표 3: θ1, d1, d2, |d2-d1|, θ2, n  (a = 2.5 cm)
A_CM = 2.5
T3 = [("20", "3.35", "3.06", "0.29", "13.52", "1.463"), ("30", "3.35", "2.86", "0.49", "19.34", "1.510"),
      ("40", "3.35", "2.63", "0.72", "24.85", "1.530"), ("50", "3.35", "2.38", "0.97", "30.46", "1.511")]
T3_AVG = "1.503"

bad = []
def check(label, shown, value):
    d = len(shown.split(".")[1]) if "." in shown else 0
    if abs(float(shown) - value) > 0.5 * 10 ** -d + 1e-9:
        bad.append(f"{label}: 사진 {shown} / 계산 {value:.4f}")

n1 = []
for th1, thr, th2, n in T1:
    v = sd(float(th1)) / sd(float(th2)); n1.append(v); check(f"표1 {th1}° 굴절률", n, v)
check("표1 평균", T1_AVG, np.mean(n1))
n2 = []
for k, tc, n in T2:
    v = 1 / sd(float(tc)); n2.append(v); check(f"표2 {k}회 굴절률", n, v)
check("표2 평균 임계각", T2_AVG[0], np.mean([float(r[1]) for r in T2])); check("표2 평균 굴절률", T2_AVG[1], np.mean(n2))
n3, th2s = [], []
for th1, d1, d2, dd, th2, n in T3:
    t1 = float(th1); d = abs(float(d2) - float(d1)); check(f"표3 {th1}° 변위", dd, d)
    t2 = math.degrees(math.atan((A_CM * sd(t1) - d) / (A_CM * math.cos(math.radians(t1)))))
    v = sd(t1) / sd(t2); th2s.append(t2); n3.append(v)
    check(f"표3 {th1}° 굴절각", th2, t2); check(f"표3 {th1}° 굴절률", n, v)
check("표3 평균", T3_AVG, np.mean(n3))

# 스넬의 법칙 직선 (sinθ1 = n·sinθ2 + b)
x = np.array([sd(float(r[2])) for r in T1]); y = np.array([sd(float(r[0])) for r in T1])
sl, ic = np.polyfit(x, y, 1)
r2 = 1 - ((y - (sl * x + ic)) ** 2).sum() / ((y - y.mean()) ** 2).sum()
# 실험 1 굴절률로 구한 횡적변위 이론값
nA = float(np.mean(n1))
def disp(t1, n):
    t2 = math.asin(sd(t1) / n); return A_CM * math.sin(math.radians(t1) - t2) / math.cos(t2)
lat = [dict(th1=float(r[0]), meas=float(r[3]), theo=disp(float(r[0]), nA)) for r in T3]
for l in lat: l["err"] = abs(l["meas"] - l["theo"]) / l["theo"] * 100
refl = [dict(th1=float(r[0]), thr=float(r[1]), diff=float(r[1]) - float(r[0])) for r in T1]

out = dict(T1=T1, T1_AVG=T1_AVG, T2=T2, T2_AVG=T2_AVG, T3=T3, T3_AVG=T3_AVG, A=A_CM,
           n1=n1, n2=n2, n3=n3, nA=nA, nB=float(np.mean(n2)), nC=float(np.mean(n3)),
           snell=dict(slope=sl, intercept=ic, r2=r2, x=x.tolist(), y=y.tolist()),
           lat=lat, refl=refl, mismatch=bad)
(ROOT / "src" / "results.json").write_text(json.dumps(out, indent=1, ensure_ascii=False))
print("불일치:", bad or "없음")
print(f"스넬 직선: sinθ1 = {sl:.4f} sinθ2 + {ic:.4f}, R² = {r2:.5f}")
print("반사각 차이:", [round(r['diff'], 1) for r in refl])
print("횡적변위 이론(n=%.3f):" % nA, [(l['th1'], l['meas'], round(l['theo'], 3), round(l['err'], 1)) for l in lat])
print("세 굴절률:", round(nA, 3), round(out['nB'], 3), round(out['nC'], 3))
