#!/usr/bin/env python3
"""채점용: 지표표 CSV + 정답(퇴사라벨 시트)으로 점수가 실제 퇴사를 얼마나 가르는지 본다.
정답은 점수 계산에 쓰지 않는다. AUC 0.5=동전 던지기, 1.0=완벽."""
import sys, csv, argparse, importlib.util, os
import openpyxl

here = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("score_risk", os.path.join(here, "score_risk.py"))
sr = importlib.util.module_from_spec(spec); spec.loader.exec_module(sr)


def auc(pos, neg):
    if not pos or not neg: return float("nan")
    w = sum((p > n) + 0.5 * (p == n) for p in pos for n in neg)
    return w / (len(pos) * len(neg))


ap = argparse.ArgumentParser()
ap.add_argument("features_csv"); ap.add_argument("workbook")
ap.add_argument("--label", default="left", help="left(90일 내 자발적 퇴사) / left_any_90d / left_any_180d")
ap.add_argument("--result", help="score_risk 결과 xlsx (직원 시트의 점수·등급을 채점)")
a = ap.parse_args()

sys.path.insert(0, here)
from test_hypotheses import load as load_label
_, lab = load_label(a.features_csv, a.workbook, a.label)

headers, data = sr.load(a.features_csv, None)
headers = [str(h) for h in headers]
cols = {}
for key, cands, w in sr.INDICATORS:
    i = sr.find_col(headers, cands)
    if i is not None: cols[key] = (i, w)
idi = sr.find_col(headers, sr.ID_HEADERS)
rows_with_id, _lab2 = load_label(a.features_csv, a.workbook, a.label)  # 사번은 입력 엑셀에서 불러온 값(파일에 없음)
ID_LIST = [r["사번"] for r in rows_with_id]
sr.prepare_ranks(headers, data, cols)

rows = []
for x in data:
    k = ID_LIST[len(rows)]
    rk = {key: sr.risk(key, x[i], headers[i]) for key, (i, w) in cols.items()}
    rows.append((k, lab.get(k), rk))
base = sum(1 for _, y, _ in rows if y == 1) / len(rows)
print(f"기준 퇴사율 {base:.1%} ({sum(1 for _,y,_ in rows if y==1)}/{len(rows)}) 라벨={a.label}\n")
print("지표별 AUC (퇴사자가 더 높은 위험도를 받는 확률)")
for key in cols:
    pos = [rk[key] for _, y, rk in rows if y == 1 and rk[key] is not None]
    neg = [rk[key] for _, y, rk in rows if y == 0 and rk[key] is not None]
    print(f"  {key:<6} {auc(pos, neg):.3f}  (퇴사자 {len(pos)}명/잔류 {len(neg)}명 값 있음)")

if a.result:
    ws = openpyxl.load_workbook(a.result, data_only=True)["직원"]
    ids = ID_LIST  # 결과의 원본 행(헤더=1행) -> 지표표의 사번으로 되돌려 채점
    res = [(ids[int(r[0]) - 2], r[2], r[3]) for r in list(ws.iter_rows(values_only=True))[1:]]
    pos = [s for k, s, g in res if lab.get(k) == 1]; neg = [s for k, s, g in res if lab.get(k) == 0]
    print(f"\n종합 점수 AUC {auc(pos, neg):.3f}")
    print("등급   인원  실제 퇴사  퇴사율   (기준 {:.1%})".format(base))
    for g in ("상", "중", "하"):
        m = [k for k, s, gg in res if gg == g]; q = sum(1 for k in m if lab.get(k) == 1)
        print(f"  {g}   {len(m):>3}   {q:>3}      {q / len(m):.1%}" if m else f"  {g}     0")
