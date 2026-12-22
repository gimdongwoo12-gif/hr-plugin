#!/usr/bin/env python3
"""4단계: 점수 방식이 '처음 보는 직원'에게도 통하는지 반복 교차검증으로 본다.
A) 고정 가중치 점수(score_risk) B) 학습 폴드에서 지표를 고르고 방향을 배우는 점수.
B는 지표 선택까지 폴드 안에서 해야 정직하다(전체 데이터로 고르면 정답을 보고 푸는 셈).
라벨을 섞은 대조군(C)도 같이 돌려, 'AUC 0.55'가 우연으로 얼마나 나오는지 보여 준다."""
import argparse, random, statistics, os, importlib.util
from test_hypotheses import H, load, num, auc

here = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("score_risk", os.path.join(here, "score_risk.py"))
sr = importlib.util.module_from_spec(spec); spec.loader.exec_module(sr)

ap = argparse.ArgumentParser()
ap.add_argument("features_csv"); ap.add_argument("workbook")
ap.add_argument("--label", default="left", help="평가할 정답(보통 90일 내 자발적 퇴사)")
ap.add_argument("--fit-label", help="학습에만 쓰는 정답. 사건이 적을 때 기간을 늘린 라벨(예 vol_180d)로 배우고 --label로 평가")
ap.add_argument("--_x",default=None); ap.add_argument("--reps", type=int, default=40)
ap.add_argument("--k", type=int, default=5, help="B에서 고를 지표 수 상한"); ap.add_argument("--thr", type=float, default=0.08)
a = ap.parse_args()
rows, lab = load(a.features_csv, a.workbook, a.label)
_, flab = load(a.features_csv, a.workbook, a.fit_label or a.label)
cols = [c for c, _, _ in H if c in rows[0]]
X = [[num(r[c]) for c in cols] for r in rows]; y = [lab[r["사번"]] for r in rows]; yf = [flab[r["사번"]] for r in rows]
n = len(y)

# A) 고정 가중치 점수
headers = list(rows[0].keys()); cm = {}
for key, cands, w in sr.INDICATORS:
    i = sr.find_col(headers, cands)
    if i is not None: cm[key] = (i, w)
sr.prepare_ranks(headers, [list(r.values()) for r in rows], cm)
sc = []
for r in rows:
    vals = list(r.values()); parts = [(sr.risk(k, vals[i], headers[i]), w) for k, (i, w) in cm.items()]
    parts = [(v, w) for v, w in parts if v is not None]; sc.append(sum(v * w for v, w in parts) / sum(w for _, w in parts))
A = auc([s for s, t in zip(sc, y) if t == 1], [s for s, t in zip(sc, y) if t == 0])


def fit_predict(tr, te, yy):
    med = []; sel = []
    for j in range(len(cols)):
        col = [X[i][j] for i in tr if X[i][j] is not None]; med.append(statistics.median(col) if col else 0)
        pos = [X[i][j] for i in tr if yy[i] == 1 and X[i][j] is not None]; neg = [X[i][j] for i in tr if yy[i] == 0 and X[i][j] is not None]
        if len(pos) >= 5 and len(neg) >= 5 and len(set(pos + neg)) > 1:
            s = auc(pos, neg) - 0.5
            if abs(s) >= a.thr: sel.append((abs(s), j, 1 if s > 0 else -1))
    sel = sorted(sel, reverse=True)[:a.k]
    if not sel: return None
    stats = {}
    for _, j, _s in sel:
        v = [X[i][j] if X[i][j] is not None else med[j] for i in tr]; m = sum(v) / len(v)
        sd = (sum((t - m) ** 2 for t in v) / len(v)) ** .5 or 1; stats[j] = (m, sd)
    return [sum(s * ((X[i][j] if X[i][j] is not None else med[j]) - stats[j][0]) / stats[j][1] for _, j, s in sel) for i in te], [cols[j] for _, j, _s in sel]


def cv(yy, seed, yfit=None):
    yfit = yfit or yy
    rnd = random.Random(seed); pi = [i for i in range(n) if yy[i] == 1]; ni = [i for i in range(n) if yy[i] == 0]
    rnd.shuffle(pi); rnd.shuffle(ni); fold = {}
    for t, i in enumerate(pi): fold[i] = t % 5
    for t, i in enumerate(ni): fold[i] = t % 5
    pred = {}; used = {}
    for f in range(5):
        te = [i for i in range(n) if fold[i] == f]; tr = [i for i in range(n) if fold[i] != f]
        out = fit_predict(tr, te, yfit)
        for i in te: pred[i] = 0.0
        if out:
            for i, s in zip(te, out[0]): pred[i] = s
            for c in out[1]: used[c] = used.get(c, 0) + 1
    return auc([pred[i] for i in range(n) if yy[i] == 1], [pred[i] for i in range(n) if yy[i] == 0]), used

res, used_all = [], {}
for s in range(a.reps):
    v, u = cv(y, s, yf); res.append(v)
    for c, k in u.items(): used_all[c] = used_all.get(c, 0) + k
null = []
for s in range(a.reps):
    perm = list(range(n)); random.Random(1000 + s).shuffle(perm); yy = [y[i] for i in perm]; yfp = [yf[i] for i in perm]; null.append(cv(yy, s, yfp)[0])
print(f"평가 라벨 {a.label} (학습 라벨 {a.fit_label or a.label}), 반복 {a.reps}회 x 5폴드\n")
print(f"A 고정 가중치 점수(학습 없음)           AUC {A:.3f}")
print(f"B 폴드 안에서 지표 선택·방향 학습        AUC {statistics.mean(res):.3f} ± {statistics.pstdev(res):.3f}  (0.5 초과 반복 {sum(v > .5 for v in res)}/{a.reps})")
print(f"C 라벨을 섞은 대조군(우연의 수준)       AUC {statistics.mean(null):.3f} ± {statistics.pstdev(null):.3f}")
print("\nB가 폴드마다 자주 고른 지표:")
for c, k in sorted(used_all.items(), key=lambda t: -t[1])[:6]: print(f"  {c}: {k}/{a.reps * 5}회")
