#!/usr/bin/env python3
"""3단계: 지표 후보 각각이 '90일 내 자발적 퇴사'와 관련 있는지 본다.
각 지표 AUC(퇴사자가 더 높은 값을 갖는 확률), 부트스트랩 95% 구간, 양측 p값(순위합 검정),
다중비교 보정 q값(Benjamini-Hochberg)을 낸다. 지표가 많을수록 우연히 좋아 보이는 게 생기므로 q값을 본다."""
import argparse, csv, math, random, sys
import openpyxl

# (열 이름, 가설 설명, 기대 방향: +면 값이 클수록 퇴사 위험)
H = [
    ("월평균초과근무(h)", "H1 최근 초과근무가 많다", +1), ("초과근무증감(h)", "H2 초과근무가 늘고 있다", +1),
    ("최근평가", "H3 평가가 낮다", -1), ("평가변화", "H4 직전 평가보다 떨어졌다", -1),
    ("근속연수", "H5 근속이 짧다", -1), ("지각횟수6m", "H6 지각이 잦다", +1),
    ("결근일수6m", "H7 결근이 많다", +1),
    ("연차사용률(페이스대비%)", "H8 연차를 적게 쓴다", -1), ("연차신청건수6m", "H9 연차 신청이 잦다", +1),
    ("연차신청비승인6m", "H9b 연차가 반려·취소된다", +1), ("최종승진후경과(년)", "H10 승진 정체가 길다", +1),
    ("승진보류횟수", "H11 승진 심사에서 보류됐다", +1), ("직급", "H12 직급이 낮다", -1),
    ("급여밴드위치", "H13 급여가 밴드 하단이다", -1), ("연봉인상률(%)", "H13b 최근 인상률이 낮다", -1),
    ("교육수료시간12m", "H14 교육 참여가 적다", -1), ("온콜횟수12m", "H15 온콜이 잦다", +1),
    ("만족도(1-5)", "H16 만족도가 낮다", -1),
    ("계약직", "H17 계약직이다", +1),
]
GRADE = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}


def num(v):
    if v in (None, ""): return None
    if v in GRADE: return GRADE[v]
    try: return float(v)
    except ValueError: return None


def ranks(xs):
    idx = sorted(range(len(xs)), key=lambda i: xs[i]); r = [0.0] * len(xs); i = 0
    while i < len(idx):
        j = i
        while j + 1 < len(idx) and xs[idx[j + 1]] == xs[idx[i]]: j += 1
        for t in range(i, j + 1): r[idx[t]] = (i + j) / 2 + 1
        i = j + 1
    return r


def auc(pos, neg):
    r = ranks(pos + neg); n1, n0 = len(pos), len(neg)
    return (sum(r[:n1]) - n1 * (n1 + 1) / 2) / (n1 * n0)


def pval(pos, neg):
    n1, n0 = len(pos), len(neg); n = n1 + n0; a = auc(pos, neg)
    allv = pos + neg; ties = {}
    for v in allv: ties[v] = ties.get(v, 0) + 1
    tc = sum(t ** 3 - t for t in ties.values())
    var = n1 * n0 / 12 * ((n + 1) - tc / (n * (n - 1)))
    if var <= 0: return 1.0
    z = (a - 0.5) * n1 * n0 / math.sqrt(var)
    return math.erfc(abs(z) / math.sqrt(2))


def load(csv_path, workbook, label):
    """label이 vol_180d처럼 vol_<N>d면 '기준일 후 N일 내 자발적 퇴사'를 퇴사라벨 시트의 유형·날짜로 직접 만든다
    (정의는 같고 기간만 늘려 사건 수를 확보). 그 외에는 시트의 열 이름."""
    import re
    from datetime import datetime, timedelta
    wbk = openpyxl.load_workbook(workbook, data_only=True, read_only=True)
    r = list(wbk["퇴사라벨"].iter_rows(values_only=True)); hd = r[0]
    m = re.fullmatch(r"vol_(\d+)d", label)
    if m:
        ov = list(wbk["개요"].iter_rows(values_only=True)); asof = next(x[1] for x in ov if x[0] == "기준일")
        asof = asof.date() if isinstance(asof, datetime) else datetime.fromisoformat(str(asof)[:10]).date()
        end = asof + timedelta(days=int(m.group(1))); ti, di = hd.index("left_type"), hd.index("left_date")
        lab = {str(x[0]): int(x[ti] == "자발적" and x[di] is not None and x[di].date() <= end) for x in r[1:]}
    else:
        li = hd.index(label); lab = {str(x[0]): x[li] for x in r[1:]}
    with open(csv_path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    if rows and "사번" not in rows[0]:
        # 지표표에는 사번이 없다(행 번호만). 정답과 이을 때만 입력 엑셀에서 같은 순서로 불러 메모리에서만 붙인다.
        er = list(wbk["v_employees_current"].iter_rows(values_only=True)); ci = er[0].index("employee_id")
        ids = [str(x[ci]) for x in er[1:] if x[ci] is not None]
        if len(ids) != len(rows): sys.exit(f"지표표 {len(rows)}행과 입력 엑셀 직원 {len(ids)}명이 맞지 않습니다. prepare_features를 다시 실행하세요.")
        for r, i in zip(rows, ids): r["사번"] = i
    return rows, lab


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("features_csv"); ap.add_argument("workbook")
    ap.add_argument("--label", default="left"); ap.add_argument("--boot", type=int, default=1000)
    ap.add_argument("--detail", action="store_true", help="p값·q값 열도 함께 보여준다(기본은 판정만)")
    a = ap.parse_args()
    rows, lab = load(a.features_csv, a.workbook, a.label)
    random.seed(7); res = []
    for col, desc, exp in H:
        if col not in rows[0]: continue
        pos = [num(r[col]) for r in rows if lab.get(r["사번"]) == 1 and num(r[col]) is not None]
        neg = [num(r[col]) for r in rows if lab.get(r["사번"]) == 0 and num(r[col]) is not None]
        if len(pos) < 5 or len(neg) < 5 or len(set(pos + neg)) < 2: continue
        A = auc(pos, neg); p = pval(pos, neg)
        bs = sorted(auc([random.choice(pos) for _ in pos], [random.choice(neg) for _ in neg]) for _ in range(a.boot))
        res.append([col, desc, exp, A, bs[int(.025 * a.boot)], bs[int(.975 * a.boot)], p, len(pos)])
    order = sorted(range(len(res)), key=lambda i: res[i][6]); m = len(res); q = [0] * m; prev = 1.0
    for rank, i in reversed(list(enumerate(order, 1))):
        prev = min(prev, res[i][6] * m / rank); q[i] = prev
    npos = sum(1 for v in lab.values() if v == 1)
    print(f"라벨 {a.label}: 퇴사 {npos}명 / 전체 {len(lab)}명, 검토한 지표 {m}개\n")
    print("AUC: 퇴사자가 잔류자보다 높은 값을 가질 확률. 0.5=동전 던지기, 1.0=완벽, 0.5보다 작으면 반대 방향.")
    print("판정: 채택 / 보류(우연일 수 있음 또는 기대와 반대 방향) / 반대 방향(채택 안 함) / 근거 없음\n")
    print(f"{'가설':<26}{'AUC':>6} {'95% 구간':>13}" + (f"{'p':>8}{'q':>7}" if a.detail else "") + "  판정")
    for i in sorted(range(m), key=lambda i: res[i][6]):
        col, desc, exp, A, lo, hi, p, _ = res[i]
        up = (A - 0.5) * exp > 0
        # q = 여러 지표를 한꺼번에 시험한 사실을 반영해 엄격하게 고친 p. 0.1 미만이면 채택한 지표 중 우연히 섞인 것이 평균 10% 이하
        verdict = "채택" if q[i] < 0.1 and up else "반대 방향(채택 안 함)" if q[i] < 0.1 else "보류(우연일 수 있음)" if p < 0.05 and up else "보류(기대와 반대 방향)" if p < 0.05 else "근거 없음"
        extra = f"{p:>8.3f}{q[i]:>7.2f}" if a.detail else ""
        print(f"{desc:<24}{A:>7.3f} [{lo:.2f},{hi:.2f}]{extra}  {verdict}")
