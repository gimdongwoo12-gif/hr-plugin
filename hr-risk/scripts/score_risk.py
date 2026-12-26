#!/usr/bin/env python3
"""인사 엑셀/CSV -> 직원별 퇴직 위험 점수와 상/중/하 등급 (openpyxl만 사용)."""
import argparse, csv, os, sys, re
import openpyxl
from datetime import datetime, date
from collections import Counter

# 지표: (키, 헤더 후보, 가중치)
# 기본 가중치는 합성 데이터(픽스처랩스)의 가설 검정에서 q<0.1로 확인된 6개 지표다. 근거가 없던 지표는 0.
# 다른 회사 데이터에서는 test_hypotheses.py로 다시 확인하고 --weights로 바꾼다.
INDICATORS = [
    ("평가변화", ["평가변화"], 20),
    ("만족도", ["만족도", "몰입도", "enps"], 20),
    ("지각", ["지각횟수", "지각"], 15),
    ("승진보류", ["승진보류횟수", "승진보류"], 15),
    ("보상", ["연봉인상률", "인상률"], 15),
    ("교육", ["교육수료시간", "교육"], 15),
    ("근속", ["근속연수", "근속", "입사일"], 0),
    ("평가", ["평가등급", "최근평가", "평가", "성과"], 0),
    ("승진정체", ["최종승진후경과", "승진후경과", "승진경과", "승진정체"], 0),
    ("초과근무", ["월평균초과근무", "초과근무", "야근"], 0),
    ("연차", ["연차사용률", "연차소진"], 0),
]
RANK_KEYS = {"지각": False, "승진보류": False, "교육": True}  # 값: True면 낮을수록 위험
RANKS = {}
# 점수 입력값이 될 수 없는 민감 정보. 열 이름에 이 낱말이 있으면 점수 계산을 멈춘다.
SENSITIVE = ["성별", "나이", "연령", "생년", "병가", "설문미응답", "혼인", "국적", "거주", "장애", "종교", "임신", "질병"]
SCORE_MEANING = "이 점수는 퇴사 확률(%)이 아닙니다. HR이 먼저 확인해야 할 순서를 나타냅니다. 점수가 높은 사람부터 면담·점검하고, 점수 50은 두 명 중 한 명이 퇴사한다는 뜻이 아닙니다."
# 5단계: 요인 -> HR이 추가로 확인할 사항. 점수는 원인을 말해 주지 않으므로 '확인 질문'으로 쓴다.
ACTIONS = {
    "평가변화": "최근 평가가 떨어진 배경(업무·목표 변화, 피드백 단절) 면담",
    "만족도": "설문에서 낮은 영역(성장·관리자·보상 인식 등) 확인 후 1:1 면담",
    "지각": "근태 패턴이 달라진 사유(출퇴근 부담·건강·몰입) 확인. 징계가 아닌 지원 관점",
    "승진보류": "보류 사유 전달 여부, 재심사 시점, 성장 경로 논의",
    "보상": "인상률과 급여 밴드 위치 점검, 보상 인식 확인",
    "교육": "성장 기회(교육·프로젝트) 논의, 참여를 막는 요인 확인",
    "초과근무": "업무량·인력 배분 점검",
    "근속": "근속 구간별 커리어 면담 필요 여부 확인",
    "평가": "평가 결과 수용도와 목표 적정성 확인",
    "승진정체": "다음 직급까지의 경로와 시점 논의",
    "연차": "연차를 쓰지 못하는 업무 사정 또는 과도한 소진 사유 확인",
}
ID_HEADERS = ["사번", "직원id", "id", "employee_id", "empno"]
DEPT_HEADERS = ["부서", "팀", "조직", "department"]
GRADE_MAP = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1, "E": 1}


def norm(s):
    return re.sub(r"[\s_()/\-\[\]]", "", str(s)).lower()


def find_col(headers, cands):
    nh = [norm(h) for h in headers]
    for c in cands:  # 후보 우선순위대로
        for i, h in enumerate(nh):
            if norm(c) in h:
                return i
    return None


def to_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("%", "").replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def years_since(v):
    if isinstance(v, (datetime, date)):
        d = v if isinstance(v, date) and not isinstance(v, datetime) else v.date()
        return (date.today() - d).days / 365.25
    try:
        d = datetime.fromisoformat(str(v)[:10]).date()
        return (date.today() - d).days / 365.25
    except Exception:
        return None


def clip(x):
    return max(0.0, min(1.0, x))


def prepare_ranks(headers, data, cols):
    """횟수·시간처럼 회사마다 규모가 다른 지표는 같은 파일 안의 순위(0~1)로 위험도를 만든다."""
    for key in RANK_KEYS:
        if key in cols:
            i = cols[key][0]
            RANKS[key] = sorted(v for v in (to_num(r[i]) if i < len(r) else None for r in data) if v is not None)


def risk(key, raw, header):
    """원값 -> 위험도 0~1. 계산 불가면 None."""
    if key in RANK_KEYS:
        n = to_num(raw); vals = RANKS.get(key)
        if n is None or not vals:
            return None
        import bisect
        lo = bisect.bisect_left(vals, n); hi = bisect.bisect_right(vals, n)
        p = (lo + 0.5 * (hi - lo)) / len(vals)
        return 1 - p if RANK_KEYS[key] else p
    if key == "평가변화":
        n = to_num(raw)
        return None if n is None else clip(-n / 2)  # 한 단계 하락 0.5, 두 단계 이상 1
    if key == "근속":
        y = years_since(raw) if "입사" in header else to_num(raw)
        if y is None:
            return None
        if y < 1: return 0.7
        if y <= 3: return 1.0
        if y <= 5: return 0.6
        if y <= 10: return 0.3
        return 0.15
    if key == "평가":
        n = to_num(raw)
        if n is None:
            n = GRADE_MAP.get(str(raw).strip().upper())
        if n is None:
            return None
        if n > 5:  # 100점 만점 가정
            return clip((80 - n) / 40)
        return clip((4 - n) / 3)
    if key == "보상":
        n = to_num(raw)
        return None if n is None else clip((5 - n) / 5)  # 0%->1, 5%이상->0
    if key == "승진정체":
        n = to_num(raw)
        return None if n is None else clip((n - 1) / 4)  # 1년->0, 5년이상->1
    if key == "초과근무":
        n = to_num(raw)
        return None if n is None else clip((n - 10) / 30)  # 10h->0, 40h이상->1
    if key == "연차":
        n = to_num(raw)
        if n is None:
            return None
        return clip(abs(n / 100 - 1.0))  # 100 = 경과 기간 페이스대로. 너무 적게/많이 쓰면 위험
    if key == "만족도":
        n = to_num(raw)
        if n is None:
            return None
        hi = 10 if n > 5 else 5
        return clip((hi - n) / (hi - 1))
    return None


def leak_check(xlsx_path, md_path, headers, data):
    """저장한 결과에 입력의 사번·이름 값이 하나라도 있으면 결과를 지우고 멈춘다(규칙을 사람 기억에만 맡기지 않는다)."""
    watch = [i for i, h in enumerate(headers) if any(x in str(h).lower() for x in ("사번", "이름", "성명", "employee_id", "name", "empno", "id"))]
    vals = {str(r[i]).strip() for r in data for i in watch if i < len(r) and r[i] not in (None, "") and len(str(r[i]).strip()) >= 3}
    if not vals:
        print("개인정보 점검: 입력에 사번·이름 열이 없어 대조할 값이 없음(결과에는 행 번호만 씀)"); return
    found = set()
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if v is not None and (str(v).strip() in vals): found.add(str(v).strip())
    wb.close()
    text = open(md_path, encoding="utf-8").read()
    found |= {v for v in vals if re.search(r"(?<![\w.])" + re.escape(v) + r"(?![\w.])", text)}
    if found:
        for p in (xlsx_path, md_path): os.remove(p)
        sys.exit(f"개인정보 점검 실패: 결과에서 사번·이름 값 {len(found)}개가 발견되어 결과 파일을 지웠습니다. 입력의 식별 열을 확인하세요.")
    print(f"개인정보 점검 통과: 입력의 사번·이름 값 {len(vals)}개가 결과 엑셀·요약에서 0건")


def load(path, sheet):
    if path.lower().endswith(".csv"):
        for enc in ("utf-8-sig", "cp949"):  # 한글 엑셀 CSV는 cp949가 흔함
            try:
                with open(path, encoding=enc, newline="") as f:
                    rows = [r for r in csv.reader(f) if any(c.strip() for c in r)]
                break
            except UnicodeDecodeError:
                continue
        return rows[0], rows[1:]
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    rows = [r for r in rows if any(c not in (None, "") for c in r)]
    return rows[0], rows[1:]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--out", default=None, help="저장 경로. 생략하면 퇴직위험_결과_<데이터 기준월>.xlsx")
    ap.add_argument("--validation", default="이 데이터로는 검증하지 않았습니다. 정답(퇴사 기록)으로 검증하기 전에는 참고용입니다.", help="검증 상태 한 줄. validate.py 결과(통과/미통과와 AUC)를 넣으면 요약 시트와 요약 글에 같이 적힌다")
    ap.add_argument("--relative", action="store_true", help="절대 점수 대신 순위로 등급: 상위 --top-high%% 상, 다음 --top-mid%% 중")
    ap.add_argument("--top-high", type=float, default=15)
    ap.add_argument("--top-mid", type=float, default=25)
    ap.add_argument("--weights", default="", help="지표 가중치 덮어쓰기. 예: 근속=10,초과근무=5 (0이면 사용 안 함)")
    ap.add_argument("--org-only", action="store_true", help="팀장 공유용: 직원 시트를 빼고 요약·조직 시트만 저장")
    ap.add_argument("--min-team", type=int, default=5, help="이 인원 미만 조직은 표본이 작아 참고용으로 표시")
    ap.add_argument("--sheet")
    ap.add_argument("--high", type=float, default=60)
    ap.add_argument("--mid", type=float, default=35)
    a = ap.parse_args()

    headers, data = load(a.input, a.sheet)
    headers = [str(h) if h is not None else "" for h in headers]
    # 파일 이름의 월은 실행한 달이 아니라 데이터 기준일의 달로 한다(기준일은 prepare_features가 지표표에 넣는다)
    asof_i = find_col(headers, ["기준일"])
    asof = next((str(r[asof_i])[:10] for r in data if asof_i is not None and asof_i < len(r) and r[asof_i] not in (None, "")), "")
    if a.out is None:
        a.out = f"퇴직위험_결과_{asof[:4]}{asof[5:7]}.xlsx" if len(asof) >= 7 else f"퇴직위험_결과_{date.today():%Y%m}.xlsx"
    cols, missing, off = {}, [], []
    ov = {k.strip(): float(v) for k, v in (t.split("=") for t in a.weights.split(",") if "=" in t)}
    for key, cands, w in INDICATORS:
        w = ov.get(key, w)
        i = find_col(headers, cands)
        if w == 0:
            off.append(key)
        elif i is None:
            missing.append(key)
        else:
            cols[key] = (i, w)
    bad = [headers[ci] for _k, (ci, _w) in cols.items() if any(x in headers[ci] for x in SENSITIVE)]
    if bad:
        sys.exit(f"민감 정보 열은 위험 점수 계산에 쓸 수 없습니다: {bad}")
    prepare_ranks(headers, data, cols)
    id_i = find_col(headers, ID_HEADERS)
    dept_i = find_col(headers, DEPT_HEADERS)
    print("사용한 지표:", ", ".join(f"{k}({headers[v[0]]})" for k, v in cols.items()) or "없음")
    print("못 찾은 지표:", ", ".join(missing) or "없음", "| 사용 안 함(가중치 0):", ", ".join(off) or "없음")
    if len(cols) < 3:
        print("경고: 사용 지표가 3개 미만이라 등급 신뢰도가 낮습니다.", file=sys.stderr)
    if not cols:
        sys.exit(1)

    out = []
    for n, r in enumerate(data, 1):
        parts, wsum = [], 0
        for key, (i, w) in cols.items():
            v = risk(key, r[i] if i < len(r) else None, headers[i])
            if v is not None:
                parts.append((key, v, w)); wsum += w
        if not parts:
            continue
        score = sum(v * w for _, v, w in parts) / wsum * 100
        grade = "상" if score >= a.high else "중" if score >= a.mid else "하"
        top = sorted(parts, key=lambda p: p[1] * p[2], reverse=True)[:2]
        reason = ", ".join(k for k, v, _ in top if v >= 0.5) or "뚜렷한 요인 없음"
        ident = n + 1  # 사번 대신 입력 파일의 행 번호(헤더가 1행). 결과에는 식별 정보를 넣지 않는다
        dept = r[dept_i] if dept_i is not None else ""
        todo = " / ".join(f"[{k}] {ACTIONS[k]}" for k, v, _ in top if v >= 0.5) or "뚜렷한 요인 없음: 정기 면담 유지"
        out.append([ident, dept, round(score, 1), grade, reason, f"{len(parts)}/{len(cols)}", todo])

    out.sort(key=lambda x: -x[2])
    total = len(out)
    scores = [o[2] for o in out]
    print(f"점수 분포: 최고 {scores[0]:g}, 상위10% {scores[total // 10]:g}, 중앙값 {scores[total // 2]:g}, 최저 {scores[-1]:g}")
    if a.relative:
        n_hi = round(total * a.top_high / 100); n_mid = round(total * (a.top_high + a.top_mid) / 100)
        for rank, o in enumerate(out):
            o[3] = "상" if rank < n_hi else "중" if rank < n_mid else "하"
    else:
        n_hi = sum(1 for o in out if o[3] == "상")
        if n_hi == 0 or n_hi > total * 0.4:
            print(f"경고: 절대 기준에서 상이 {n_hi}명입니다. 점수가 한쪽으로 몰린 데이터라 --high/--mid를 조정하거나 --relative를 쓰세요.", file=sys.stderr)
    cnt = Counter(o[3] for o in out)

    # 조직 등급: 평균점수가 아니라 '상 등급 비율'로 본다.
    # 평균은 소수의 고위험자를 희석하지만, 비율은 한 팀에 위험이 몰렸는지 바로 드러난다.
    teams = {}
    for o in out:
        teams.setdefault(o[1] or "(부서 없음)", []).append(o)
    org = []
    for name, ms in teams.items():
        n = len(ms)
        hi = sum(1 for m in ms if m[3] == "상")
        avg = sum(m[2] for m in ms) / n
        ratio = hi / n
        g = "상" if ratio >= 0.2 or avg >= a.high else "중" if ratio >= 0.1 or avg >= a.mid else "하"
        note = f"{n}명 미만 표본, 참고용" if n < a.min_team else ""
        org.append([name, n, hi, round(ratio * 100, 1), round(avg, 1), g, note])
    org.sort(key=lambda x: (-x[3], -x[4]))

    # 핵심 요약 3줄
    factor = Counter()
    for o in out:
        if o[3] == "상":
            for k in o[4].split(", "):
                if k != "뚜렷한 요인 없음":
                    factor[k] += 1
    top_f = ", ".join(k for k, _ in factor.most_common(2)) or "특정 요인 없음"
    hot = [x for x in org if x[5] == "상" and not x[6]][:3] or [x for x in org if x[5] == "상"][:3]
    hot_s = ", ".join(f"{x[0]}({x[3]:g}%)" for x in hot) or "없음"
    pct = lambda g: round(cnt[g] / total * 100, 1) if total else 0
    summary = [
        f"전체 {total}명 중 상 {cnt['상']}명({pct('상')}%), 중 {cnt['중']}명, 하 {cnt['하']}명",
        f"상 등급의 주된 요인: {top_f}",
        f"위험이 몰린 조직(상 등급 비율): {hot_s}",
    ]

    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws.title = "직원"
    ws.append(["원본 행", "부서", "확인 우선 점수", "등급", "주요 요인", "사용 지표 수", "HR 확인 사항", "확인 순서"])
    sizes = Counter(o[1] for o in out)
    for rank, o in enumerate(out, 1):  # 점수 높은 순이 곧 확인 순서. 인원이 적은 부서는 부서명만으로 사람이 특정되므로 가린다
        ws.append([o[0], o[1] if sizes[o[1]] >= a.min_team else "(소규모 조직)", *o[2:], rank])
    wo = wb.create_sheet("조직")
    wo.append(["조직", "인원", "상 인원", "상 비율(%)", "평균점수", "조직 등급", "비고"])
    for x in org:
        wo.append(x)
    s2 = wb.create_sheet("요약", 0)
    s2.append(["핵심 요약"])
    for line in summary:
        s2.append([line])
    s2.append([])
    s2.append(["점수의 의미", SCORE_MEANING])
    s2.append([])
    s2.append(["등급", "인원", "비율(%)"])
    for g in ("상", "중", "하"):
        s2.append([g, cnt[g], pct(g)])
    s2.append([])
    s2.append(["직원 기준", f"점수 순위 상위 {a.top_high:g}% 상, 다음 {a.top_mid:g}% 중, 나머지 하 (상대 평가)" if a.relative else f"상 ≥ {a.high:g}, 중 ≥ {a.mid:g}, 하 그 미만"])
    s2.append(["조직 기준", "상 인원 비율 20% 이상(또는 평균 상 기준 이상)=상, 10% 이상=중, 그 미만=하"])
    s2.append(["주의", "면담 우선순위용 보조 지표이며 퇴사 확률이 아닙니다. 이름·사번 등 개인 식별 정보는 포함하지 않습니다. 원본 행은 입력 엑셀의 행 번호입니다."])
    s2.append(["한계", "가중치는 일반 가정이며 회사 데이터로 검증되지 않았습니다(합성 데이터 시험에서 변별력 미확인). 등급은 참고용입니다."])
    s2.append(["기준일", asof or "알 수 없음"])
    s2.append(["검증 상태", a.validation])
    if a.org_only:
        del wb["직원"]
    wb.save(a.out)

    # 3줄 요약 글 + 위험 판단 근거 (개인 식별 정보 없음)
    MEANING = {"평가변화": "직전 확정 평가보다 하락", "만족도": "설문 만족도가 낮음", "지각": "최근 6개월 지각이 파일 안에서 많은 편",
               "승진보류": "승진 심사에서 보류된 횟수", "보상": "최근 연봉 인상률이 낮음", "교육": "최근 12개월 교육 수료 시간이 적음",
               "근속": "근속 구간", "평가": "최근 평가 등급이 낮음", "승진정체": "마지막 승진 후 경과 기간", "초과근무": "월평균 초과근무", "연차": "연차 사용 페이스"}
    md = ["# 퇴직 위험 월간 요약", "", f"기준일: {asof or '알 수 없음'}", "", "## 핵심 3줄", *[f"{i}. {l}" for i, l in enumerate(summary, 1)], "",
          "## 점수의 의미", "", f"- {SCORE_MEANING}", "", "## 위험 판단 근거", "", "**상 등급에서 많이 나온 요인**", ""]
    md += [f"- {k}: {c}명 ({MEANING.get(k, k)})" for k, c in factor.most_common(4)] or ["- 특정 요인 없음"]
    md += ["", "**점수에 쓴 지표와 가중치**", ""]
    md += [f"- {k} (가중치 {w:g}): {MEANING.get(k, k)}" for k, (_, w) in cols.items()]
    md += ["", "**위험이 몰린 조직** (상 등급 비율 기준)", ""]
    md += [f"- {x[0]}: 상 {x[2]}명 / {x[1]}명 ({x[3]:g}%), 조직 등급 {x[5]}" + (f" ({x[6]})" if x[6] else "") for x in org[:5]]
    md += ["", "## 이 결과를 얼마나 믿을 수 있나", "", f"- {a.validation}", "", "## 한계", "", "- 면담 우선순위용 보조 지표이며 퇴사 확률이 아닙니다. 평가·징계·불이익의 근거로 쓰지 않습니다.",
           "- 가중치는 합성 데이터에서 확인한 값입니다. 자기 회사 데이터로 재검증하기 전에는 참고용입니다.",
           "- 이름·사번 등 개인 식별 정보는 포함하지 않았습니다."]
    md_path = re.sub(r"\.xlsx$", "", a.out) + "_요약.md"
    open(md_path, "w", encoding="utf-8").write("\n".join(md) + "\n")
    leak_check(a.out, md_path, headers, data)
    print("\n".join("- " + l for l in summary))
    print(f"저장: {a.out}")


if __name__ == "__main__":
    main()
