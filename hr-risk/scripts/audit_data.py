#!/usr/bin/env python3
"""1~2단계: 퇴사 라벨 정의 확인 + 데이터 누락·중복·누수 점검. 분석 전에 항상 돌린다."""
import argparse, sys
from datetime import datetime, date, timedelta
from collections import Counter, defaultdict
import openpyxl


def d(v):
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    try: return datetime.fromisoformat(str(v)[:10]).date()
    except Exception: return None


ap = argparse.ArgumentParser()
ap.add_argument("workbook"); ap.add_argument("--asof"); ap.add_argument("--horizon", type=int, default=90)
a = ap.parse_args()
wb = openpyxl.load_workbook(a.workbook, data_only=True, read_only=True)
T = lambda n: [dict(zip(r[0], x)) for r in [list(wb[n].iter_rows(values_only=True))] for x in r[1:] if any(c not in (None, "") for c in x)] if n in wb.sheetnames else []
asof = d(a.asof) if a.asof else next((d(r["내용"]) for r in T("개요") if r["항목"] == "기준일"), None)
end = asof + timedelta(days=a.horizon)
print(f"[질문] 기준일 {asof} 재직자 중, {asof} 이후 {a.horizon}일(~{end}) 안에 자발적으로 퇴사하는가\n")

E = T("v_employees_current"); ids = [str(e["employee_id"]) for e in E]
print(f"[대상] {len(ids)}명, 상태 {dict(Counter(e['employment_status'] for e in E))}, 고용형태 {dict(Counter(e['employment_type'] for e in E))}")
print(f"       중복 사번 {len(ids) - len(set(ids))}건")

lab = T("퇴사라벨")
if lab:
    bad = [l for l in lab if (l["left"] == 1) != (l["left_type"] == "자발적" and l["left_date"] and d(l["left_date"]) <= end)]
    print(f"[라벨] left=1 {sum(1 for l in lab if l['left']==1)}명 ({sum(1 for l in lab if l['left']==1)/len(lab):.1%}); 퇴사 유형 {dict(Counter(l['left_type'] for l in lab if l['left_type']))}")
    print(f"       '{a.horizon}일 내 자발적'이라는 정의와 어긋나는 행 {len(bad)}건")
    late = [l for l in lab if l["left"] == 1 and d(l["left_date"]) <= asof]
    print(f"       기준일 이전에 이미 퇴사한 라벨 {len(late)}건")
    ob = {d(l["observed_until"]) for l in lab}
    print(f"       관측 종료일 {sorted(ob)} (기준일+{a.horizon}일보다 {'길다' if min(ob) >= end else '짧다: 일부는 90일을 다 못 지켜봄'})")

def dup(sheet, keyf):
    c = Counter(keyf(r) for r in T(sheet)); return sum(v - 1 for v in c.values() if v > 1)
print("\n[중복]")
print(f"  근태 (사번,월) {dup('v_attendance_monthly', lambda r: (r['employee_id'], r['pay_month']))}건, "
      f"평가 (사번,주기) {dup('hr_performance_reviews', lambda r: (r['employee_id'], r['cycle_id']))}건, "
      f"보상 comp_id {dup('hr_compensation_history', lambda r: r['comp_id'])}건, "
      f"설문응답 (설문,사번) {dup('hr_survey_responses', lambda r: (r['survey_id'], r['employee_id']))}건")

print("\n[기준일 이후 정보 (분석에서 반드시 제외)]")
att = T("v_attendance_monthly"); fa = [r for r in att if str(r["pay_month"]) > f"{asof:%Y-%m}"]
print(f"  근태 {len(fa)}행 (기준일 이후 달: {sorted({str(r['pay_month']) for r in fa})})")
pa = T("hr_personnel_actions"); print(f"  발령 {sum(1 for r in pa if d(r['effective_date']) > asof)}행, 그중 퇴사 {sum(1 for r in pa if d(r['effective_date']) > asof and r['action_type']=='퇴사')}행 <- 정답 그 자체")
pr = T("hr_performance_reviews"); print(f"  평가 {sum(1 for r in pr if r['finalized_at'] and d(r['finalized_at']) > asof)}행 (확정일이 기준일 이후: {sorted({r['cycle_id'] for r in pr if r['finalized_at'] and d(r['finalized_at']) > asof})})")
lr = T("hr_leave_requests"); print(f"  휴가신청 시작일이 기준일 이후 {sum(1 for r in lr if d(r['start_date']) > asof)}행 (승인된 미래 휴가는 계획일 뿐 사용 이력이 아님)")
print(f"  보상 효력일이 기준일 이후 {sum(1 for r in T('hr_compensation_history') if d(r['effective_from']) > asof)}행")

print("\n[누락]")
per = defaultdict(set)
for r in att:
    if str(r["pay_month"]) <= f"{asof:%Y-%m}": per[str(r["employee_id"])].add(str(r["pay_month"]))
cnt = Counter(len(per.get(i, ())) for i in ids)
print(f"  기준일까지 근태 개월 수 분포 {dict(sorted(cnt.items()))}  (입사 1년 미만이면 짧은 게 정상)")
short = [e for e in E if len(per.get(str(e['employee_id']), ())) < min(12, int(e['tenure_years'] * 12))]
print(f"  재직기간에 비해 근태 개월이 모자란 직원 {len(short)}명")
print(f"  최근 평가 없음 {sum(1 for e in E if not e['last_rating'])}명, 기준일까지 확정 평가 이력 없음 "
      f"{len(ids) - len({str(r['employee_id']) for r in pr if r['finalized_at'] and d(r['finalized_at']) <= asof})}명")
resp = T("hr_survey_responses"); print(f"  설문 응답 상태 {dict(Counter(r['status'] for r in resp))}")
ch = [r for r in T("hr_compensation_history") if r["change_pct"] is None]; print(f"  보상 이력 중 인상률 빈칸 {len(ch)}행 (입사 시점 행이면 정상)")
H = {str(r["employee_id"]): d(r["hire_date"]) for r in T("hr_employees")}
mm = [i for e, i in ((e, str(e["employee_id"])) for e in E) if i in H and H[i] != d(e["hire_date"])]
print(f"  두 시트의 입사일 불일치 {len(mm)}명")
td = [e for e in E if abs((asof - d(e['hire_date'])).days / 365.25 - e['tenure_years']) > 0.05]
print(f"  근속연수가 입사일·기준일과 안 맞는 직원 {len(td)}명")
print("\n[의미 주의] 근태 overtime_hours=월 초과근무 시간, late_count=지각 횟수 (조퇴 필드는 없음), recognized_hours=인정 근로시간. "
      "휴직자는 근태가 비어 있을 수 있음.")
