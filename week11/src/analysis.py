"""11주차(실험 10) 빛의 회절 및 간섭: 데이터 문서 값을 정리하고 계산으로 검증 -> results.json"""
import json, math
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
LAM = 632.8e-6  # mm
# 1. 단일슬릿 (데이터 문서 그대로)
S_D = "860"
SINGLE = {"A": ("0.02", ["25.5", "25.0", "25.5", "26.0", "25.0", "25.5"], "25.42", "0.0316", "0.0296", "6.58%"),
          "B": ("0.04", ["12.0", "12.5", "12.0", "12.5", "12.0", "12.5"], "12.25", "0.0158", "0.0142", "9.96%"),
          "C": ("0.08", ["6.10", "6.00", "6.20", "6.10", "6.05", "6.15"], "6.10", "0.00791", "0.00709", "10.33%")}
# 2. 이중슬릿 (데이터 문서 그대로): b, d, x×6, 평균, 세부무늬 개수, d실험값, b이론값, b실험값, 오차율
D_D = "760"
DOUBLE = {"A": ("0.04", "0.25", ["0.90", "0.90", "0.85", "0.90", "0.90", "0.90"], "0.89", "11", "0.270", "0.04", "0.045", "12.58%"),
          "B": ("0.04", "0.50", ["0.45", "0.40", "0.45", "0.45", "0.40", "0.45"], "0.43", "25", "0.559", "0.04", "0.045", "11.84%"),
          "C": ("0.08", "0.25", ["0.90", "0.90", "0.95", "0.90", "0.95", "0.90"], "0.92", "5", "0.261", "0.08", "0.087", "8.91%"),
          "D": ("0.08", "0.50", ["0.45", "0.45", "0.45", "0.45", "0.40", "0.45"], "0.44", "11", "0.547", "0.08", "0.091", "13.86%")}

bad, fixes = [], {}
def check(label, shown, value, key=None, fmt=None):
    s = shown.rstrip("%"); d = len(s.split(".")[1]) if "." in s else 0
    if abs(float(s) - value) > 0.5 * 10 ** -d + 1e-9:
        bad.append(f"{label}: 문서 {shown} / 계산 {value:.4f}")
        if key: fixes[key] = fmt.format(value) + ("%" if shown.endswith("%") else "")

single = {}
for k, (b, xs, avg, st, se, er) in SINGLE.items():
    b = float(b); m = sum(map(float, xs)) / 6; D = float(S_D)
    check(f"단일 {k} 평균", avg, m); st_v = LAM / b; se_v = float(avg) / D
    check(f"단일 {k} sin이론", st, st_v); check(f"단일 {k} sin실험", se, se_v)
    e = abs(se_v - st_v) / st_v * 100; check(f"단일 {k} 오차율", er, e)
    single[k] = dict(b=b, x=m, x_theo=D * LAM / b, sin_t=st_v, sin_e=se_v, err=e, xb=m * b)

double = {}
for k, (b, d, xs, avg, n, dexp, bth, bexp, er) in DOUBLE.items():
    b, d, D, N = float(b), float(d), float(D_D), int(n)
    m = sum(map(float, xs)) / 6; check(f"이중 {k} 평균", avg, m)
    dv = D * LAM / (2 * float(avg)); check(f"이중 {k} d실험값", dexp, dv)
    r = d / b
    half = abs(r * 2 - round(r * 2)) < 1e-9 and round(r * 2) % 2 == 1  # d/b가 반정수배(예: 12.5)
    # 세부무늬 개수 N: 정수배로 보면 N = 2d/b − 1, 반정수배면 N = 2d/b (반올림하지 않은 d 사용)
    bv = 2 * dv / N if half else 2 * dv / (N + 1)
    check(f"이중 {k} b실험값", bexp, bv, key=f"{k}_b", fmt="{:.3f}")
    ev = abs(bv - b) / b * 100; check(f"이중 {k} 오차율", er, ev, key=f"{k}_err", fmt="{:.2f}")
    n_theo = 2 * math.floor(r) + 1 if abs(r - round(r)) > 1e-9 else 2 * round(r) - 1
    double[k] = dict(half=half, m_int=round(r), round_err=abs(r / round(r) - 1) * 100 if not half else 0.0,
                     edge=(math.sin(math.pi * math.floor(r) / r) / (math.pi * math.floor(r) / r)) ** 2 * 100, b=b, d=d, x=m, x_theo=D * LAM / (2 * d), d_exp=dv, d_err=abs(dv - d) / d * 100,
                     N=N, N_theo=n_theo, ratio=r, b_exp=bv, b_err=ev)

out = dict(lam_nm=632.8, S_D=S_D, D_D=D_D, SINGLE=SINGLE, DOUBLE=DOUBLE, single=single, double=double,
           mismatch=bad, fixes=fixes)
(ROOT / "src" / "results.json").write_text(json.dumps(out, indent=1, ensure_ascii=False))
print("불일치:", bad or "없음"); print("고친 값:", fixes)
for k, v in single.items(): print("단일", k, {a: round(c, 4) for a, c in v.items()})
for k, v in double.items(): print("이중", k, {a: (round(c, 4) if isinstance(c, float) else c) for a, c in v.items()})
