#!/usr/bin/env python3
"""여러 시트로 나뉜 인사 엑셀을 직원 1명 = 1행의 지표표(CSV)로 합친다.
기준일 이후 기록(미래 달 근태, 퇴사 발령, 확정 전 평가)은 쓰지 않는다.
이름·나이·성별 등 개인·보호 속성과, 병가 사용·설문 미응답처럼 건강·응답 여부를 드러내는 민감 정보는
지표표에 넣지 않는다(점수의 입력값이 될 수 없게 처음부터 만들지 않는다).

사번도 지표표에 쓰지 않는다. 직원은 `행`(v_employees_current 시트의 순서 번호, 1부터)으로만 가리키고,
정답과 이을 때만 검증 스크립트가 입력 엑셀에서 사번을 그때그때 불러 쓴다(파일로 남기지 않는다)."""
import argparse, csv, os, sys
from datetime import datetime, date, timedelta
from collections import defaultdict
import openpyxl

RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}
COLS = ["행", "부서", "근속연수", "최근평가", "연봉인상률(%)", "최종승진후경과(년)", "월평균초과근무(h)",
        "연차사용률(페이스대비%)", "만족도(1-5)",
        # 확장 지표
        "초과근무증감(h)", "평가변화", "지각횟수6m", "결근일수6m", "연차신청건수6m",
        "연차신청비승인6m", "승진보류횟수", "직급", "급여밴드위치", "교육수료시간12m", "온콜횟수12m",
        "계약직", "기준일"]


def d(v):
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    try: return datetime.fromisoformat(str(v)[:10]).date()
    except Exception: return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input"); ap.add_argument("--out", default="작업파일/직원_지표.csv")
    ap.add_argument("--asof"); ap.add_argument("--months", type=int, default=6)
    a = ap.parse_args()
    wb = openpyxl.load_workbook(a.input, data_only=True, read_only=True)

    def T(n):
        if n not in wb.sheetnames: return []
        r = list(wb[n].iter_rows(values_only=True))
        return [dict(zip(r[0], x)) for x in r[1:] if any(c not in (None, "") for c in x)]

    asof = d(a.asof) if a.asof else next((d(r["내용"]) for r in T("개요") if r["항목"] == "기준일"), None)
    if asof is None: sys.exit("기준일을 알 수 없습니다. --asof 로 지정하세요.")
    am = f"{asof:%Y-%m}"
    emps = T("v_employees_current")
    if not emps: sys.exit("v_employees_current 시트가 없습니다.")

    raise_pct, band, last_promo, deferred = {}, {}, {}, defaultdict(int)
    for r in sorted(T("hr_compensation_history"), key=lambda r: str(d(r["effective_from"]))):
        if d(r["effective_from"]) <= asof:
            k = str(r["employee_id"])
            if r.get("change_pct") is not None: raise_pct[k] = r["change_pct"]
            if r.get("band_max_krw10k") and r["band_max_krw10k"] > r["band_min_krw10k"]:
                band[k] = (r["base_annual_krw10k"] - r["band_min_krw10k"]) / (r["band_max_krw10k"] - r["band_min_krw10k"])
    for r in T("hr_personnel_actions"):
        dt = d(r["effective_date"])
        if r["action_type"] == "승진" and dt and dt <= asof:
            k = str(r["employee_id"]); last_promo[k] = max(last_promo.get(k, dt), dt)
    for r in T("hr_promotion_reviews"):
        if r["result"] == "보류" and r["decided_at"] and d(r["decided_at"]) <= asof:
            deferred[str(r["employee_id"])] += 1

    att = defaultdict(dict)
    for r in T("v_attendance_monthly"):
        if str(r["pay_month"]) <= am: att[str(r["employee_id"])][str(r["pay_month"])] = r
    def recent(k, field, n, skip=0):
        ms = sorted(att.get(k, {}))
        ms = ms[:len(ms) - skip] if skip else ms
        return [att[k][m][field] or 0 for m in ms[-n:]]

    rv = defaultdict(list)
    for r in T("hr_performance_reviews"):
        if r["finalized_at"] and d(r["finalized_at"]) <= asof and r["final_rating"] in RATING:
            rv[str(r["employee_id"])].append((str(r["cycle_id"]), RATING[r["final_rating"]]))

    lv, lv_no = defaultdict(int), defaultdict(int)
    for r in T("hr_leave_requests"):
        dt = d(r["start_date"]); rq = d(r["requested_at"])
        if dt and asof - timedelta(days=183) < dt <= asof and r["leave_type"] == "연차":
            lv[str(r["employee_id"])] += 1
            if r["status"] != "승인": lv_no[str(r["employee_id"])] += 1
    tr, oc = defaultdict(float), defaultdict(int)
    for r in T("hr_training_enrollments"):
        if r["status"] == "수료" and r["completed_at"] and asof - timedelta(days=365) < d(r["completed_at"]) <= asof:
            tr[str(r["employee_id"])] += r["hours"] or 0
    for r in T("hr_oncall_shifts"):
        if asof - timedelta(days=365) < d(r["week_start"]) <= asof: oc[str(r["employee_id"])] += 1

    closed = {r["survey_id"]: d(r["closed_at"]) for r in T("hr_surveys")}
    valid = [s for s, c in closed.items() if c and c <= asof]
    sat = {}
    if valid:
        latest = max(valid, key=lambda s: closed[s])
        likert = {r["question_id"] for r in T("hr_survey_questions") if r["survey_id"] == latest and r["scale"] == "likert5"}
        acc = defaultdict(list)
        for r in T("hr_survey_answers"):
            if r["question_id"] in likert and r["value"] is not None: acc[str(r["employee_id"])].append(r["value"])
        sat = {k: sum(v) / len(v) for k, v in acc.items()}

    mean = lambda v: sum(v) / len(v) if v else None
    R = lambda x, n=2: "" if x is None else round(x, n)
    os.makedirs(os.path.dirname(a.out) or ".", exist_ok=True)
    note = os.path.join(os.path.dirname(a.out) or ".", "공유금지.txt")
    open(note, "w", encoding="utf-8").write("이 폴더는 계산용 작업 자료입니다. 사번·이름은 들어 있지 않지만(행 번호만 있음) 직원 단위 값이므로 결과 파일과 따로 보관하고 공유하지 마세요.\n")
    with open(a.out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f); w.writerow(COLS)
        for seq, e in enumerate(emps, 1):
            k = str(e["employee_id"]); hire = d(e["hire_date"]); base = last_promo.get(k, hire)
            g, u = e.get("annual_leave_granted"), e.get("annual_leave_used")
            elapsed = max((asof - date(asof.year, 1, 1)).days / 365.0, 0.05)
            leave = min(u / g / elapsed * 100, 300) if g and u is not None else None
            o3, o_prev = recent(k, "overtime_hours", 3), recent(k, "overtime_hours", 3, skip=3)
            o6 = recent(k, "overtime_hours", a.months)
            chg = (mean(o3) - mean(o_prev)) if len(o_prev) >= 3 and len(o3) >= 3 else None
            rr = sorted(rv.get(k, []))
            dr = rr[-1][1] - rr[-2][1] if len(rr) >= 2 else None
            w.writerow([seq, e["org_unit_name"], e["tenure_years"], e["last_rating"], R(raise_pct.get(k), 1),
                        R((asof - base).days / 365.25 if base else None), R(mean(o6), 1), R(leave, 1), R(sat.get(k)),
                        R(chg, 1), "" if dr is None else dr, sum(recent(k, "late_count", 6)) if att.get(k) else "",
                        sum(recent(k, "absent_days", 6)) if att.get(k) else "",
                        lv[k], lv_no[k], deferred[k], e["grade_level"], R(band.get(k)), tr[k], oc[k],
                        1 if "계약" in str(e["employment_type"]) else 0, asof.isoformat()])
    print(f"기준일 {asof}, 직원 {len(emps)}명, 지표 {len(COLS) - 3}개 -> {a.out}")


if __name__ == "__main__":
    main()
