"""12주차(실험 11) 회절격자의 격자상수 측정: 데이터 시트 값을 정리하고 계산으로 검증 -> results.json"""
import json, math
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sd = lambda a: math.sin(math.radians(a))
# 표 1 (데이터 시트 그대로)
T1 = dict(n="600", d="0.001667",
          th_p=["-23.775", "-54.750", "-79.650"], th=["24.075", "55.200", "80.400"],
          two=["47.850", "109.950", "160.050"], phi=["23.925", "54.975", "80.025"],
          lam=["0.000676", "0.000682", "0.000547"], lam_avg="0.635")
# 표 2
T2 = dict(lam="0.000680",
          th_p=["-11.475", "-23.625", "-37.125"], th=["11.775", "24.075", "37.725"],
          two=["23.250", "47.700", "74.850"], phi=["11.625", "23.850", "37.425"],
          n=["296.33", "297.31", "297.90"], n_avg="297.18")

bad = []
def check(label, shown, value):
    d = len(shown.split(".")[1]) if "." in shown else 0
    if abs(float(shown) - value) > 0.5 * 10 ** -d + 1e-9:
        bad.append(f"{label}: 시트 {shown} / 계산 {value:.6f}")

n1 = float(T1["n"]); check("표1 격자상수", T1["d"], 1 / n1)
lams = []
for m in (1, 2, 3):
    i = m - 1; tp, t = float(T1["th_p"][i]), float(T1["th"][i])
    check(f"표1 {m}차 2Φ", T1["two"][i], t - tp); check(f"표1 {m}차 Φ", T1["phi"][i], (t - tp) / 2)
    l = sd(float(T1["phi"][i])) / (m * n1); lams.append(l); check(f"표1 {m}차 λ", T1["lam"][i], l)
check("표1 평균 λ(μm)", T1["lam_avg"], sum(lams) / 3 * 1000)
lam12 = (lams[0] + lams[1]) / 2
check("표2 사용 λ (=1,2차 평균)", T2["lam"], lam12)
lam2 = float(T2["lam"]); ns = []
for m in (1, 2, 3):
    i = m - 1; tp, t = float(T2["th_p"][i]), float(T2["th"][i])
    check(f"표2 {m}차 2Φ", T2["two"][i], t - tp); check(f"표2 {m}차 Φ", T2["phi"][i], (t - tp) / 2)
    nv = sd(float(T2["phi"][i])) / (m * lam2); ns.append(nv); check(f"표2 {m}차 n", T2["n"][i], nv)
check("표2 평균 n", T2["n_avg"], sum(ns) / 3)

out = dict(T1=T1, T2=T2, mismatch=bad,
           lams=lams, lam_avg3=sum(lams) / 3, lam12=lam12,
           sin1=[sd(float(p)) for p in T1["phi"]], sin2=[sd(float(p)) for p in T2["phi"]],
           need3=3 * n1 * lam12,                     # 3차에 필요한 sinΦ (>1 이면 불가능)
           lam_max3=1 / (3 * n1),                    # 3차가 생길 수 있는 최대 파장 (mm)
           m_max=math.floor(1 / (n1 * lam12)),       # 표1 격자에서 생길 수 있는 최대 차수
           offset1=[(float(t) + float(tp)) / 2 for t, tp in zip(T1["th"], T1["th_p"])],
           offset2=[(float(t) + float(tp)) / 2 for t, tp in zip(T2["th"], T2["th_p"])],
           lam_diff12=abs(lams[1] - lams[0]) / lams[0] * 100,
           n_with_635=[sd(float(T2["phi"][m - 1])) / (m * float(T1["lam_avg"]) / 1000) for m in (1, 2, 3)],
           n2_avg=sum(ns) / 3, n_spread=(max(ns) - min(ns)) / (sum(ns) / 3) * 100)
out["n2_avg_635"] = sum(out["n_with_635"]) / 3
(ROOT / "src" / "results.json").write_text(json.dumps(out, indent=1, ensure_ascii=False))
print("불일치:", bad or "없음")
for k in ("lams", "lam_avg3", "lam12", "sin1", "sin2", "need3", "lam_max3", "m_max", "offset1", "offset2", "lam_diff12", "n2_avg", "n_spread", "n2_avg_635"):
    print(k, out[k])
