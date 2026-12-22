#!/usr/bin/env python3
"""hr-risk 결과 엑셀 + 같은 달 원본 인사데이터 -> 단일 HTML 대시보드 2개.

  dashboard.html        HR 담당자 내부용 (직원은 원본 행 번호, 점수 숫자 표시, 메모 기능)
  dashboard_share.html  보고·공유용   (직원은 무작위 가명 ID, 점수 숫자 없음, 읽기 전용)

점수·등급은 결과 엑셀의 값을 그대로 쓴다(여기서 다시 계산하지 않는다). 원본에서는 야근·평가·인상률·지각과
월별 야근만 읽고, 이름·사번·생년월일·거주지 열은 데이터로 쓰지 않는다. 사번·이름은 생성 직후 점검에서
'새어 나갔는지 대조'하는 용도로만 메모리에 잠깐 올린다.
저장 직후 점검에 걸리면 두 HTML을 지우고 종료코드 1로 멈춘다.
"""
import argparse, bisect, json, os, re, secrets, sys
from collections import defaultdict, Counter
from datetime import datetime, date, timedelta

import openpyxl

RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}
SMALL = 5                      # 이 인원 미만 부서는 '(소규모 조직)'으로 합친다
SMALL_LABEL = "(소규모 조직)"
HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(os.path.dirname(HERE), "templates", "dashboard.template.html")


OUT_DIR = None                 # 멈출 때 이전 실행 파일이 남아 있는지 알리기 위한 출력 폴더


def die(msg):
    print(msg, file=sys.stderr)
    old = [n for n in ("dashboard.html", "dashboard_share.html")
           if OUT_DIR and os.path.exists(os.path.join(OUT_DIR, n))]
    if old:
        print(f"주의: {OUT_DIR} 의 {', '.join(old)} 는 이전 실행에서 만든 파일입니다. 이번 결과가 아닙니다.", file=sys.stderr)
    sys.exit(1)


def todate(v):
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    try:
        return datetime.fromisoformat(str(v)[:10]).date()
    except ValueError:
        return None


def rows_of(wb, name, need=True):
    if name not in wb.sheetnames:
        if need:
            die(f"'{name}' 시트가 없습니다.")
        return None
    r = list(wb[name].iter_rows(values_only=True))
    if not r:
        return []
    hd = list(r[0])
    return [dict(zip(hd, x)) for x in r[1:]]


def mean(v):
    v = [x for x in v if x is not None]
    return sum(v) / len(v) if v else None


def r1(x, n=1):
    return None if x is None else round(x, n)


# ---------------------------------------------------------------- 결과 엑셀
def read_result(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    for s in ("요약", "직원", "조직"):
        if s not in wb.sheetnames:
            die(f"결과 엑셀에 '{s}' 시트가 없습니다(hr-risk 결과 형식이 아닙니다).")
    summ = {}
    grades = {}
    for r in wb["요약"].iter_rows(values_only=True):
        if r and r[0] is not None and len(r) > 1 and r[1] is not None:
            if r[0] in ("상", "중", "하"):
                grades[r[0]] = r[1]
            else:
                summ[str(r[0])] = r[1]
    emps = rows_of(wb, "직원")
    need = ["원본 행", "부서", "등급", "확인 우선 점수", "확인 순서"]
    if emps and any(c not in emps[0] for c in need):
        die("결과 '직원' 시트의 열 이름이 맞지 않습니다. 필요한 열: " + ", ".join(need) +
            " (예전 결과이면 hr-risk를 다시 실행하세요)")
    orgs = rows_of(wb, "조직")
    return summ, grades, emps, orgs


def read_md_weights(result_path):
    """요약 글(_요약.md)에서 '점수에 쓴 지표와 가중치' 줄을 읽는다. 없으면 None."""
    md = re.sub(r"\.xlsx$", "", result_path) + "_요약.md"
    if not os.path.exists(md):
        return None
    out, on = [], False
    for line in open(md, encoding="utf-8"):
        if line.startswith("**점수에 쓴 지표와 가중치**"):
            on = True
            continue
        if on:
            if line.startswith("- "):
                out.append(line[2:].strip())
            elif line.strip() == "":
                if out:
                    break
            else:
                break
    return out or None


# ---------------------------------------------------------------- 직원별 6개 지표(육각형)
# 점수를 새로 매기는 것이 아니라 결과에 이미 반영된 6개 지표를 펼쳐 보여 준다.
# 지표 정의와 환산식은 hr-risk(prepare_features.py, score_risk.py)와 같고, 결과 점수와 맞지 않는 직원은 그리지 않는다.
AXES = [("chg", "평가 변화", 20), ("sat", "설문 만족도", 20), ("late", "지각(6개월)", 15),
        ("defer", "승진 보류", 15), ("raise", "인상률", 15), ("train", "교육(12개월)", 15)]


def hexagon(path, emp, asof):
    """직원 순서대로 (원값 6개, 주의 정도 0~1 6개)를 돌려준다. 없는 값은 None."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    T = lambda n: rows_of(wb, n, need=False)
    am = asof.strftime("%Y-%m")
    k_of = lambda r: str(r["employee_id"])
    raw = {a: {} for a, _, _ in AXES}

    att = T("v_attendance_monthly")
    if att is not None:
        by = defaultdict(dict)
        for r in att:
            if str(r["pay_month"]) <= am:
                by[k_of(r)][str(r["pay_month"])] = r.get("late_count") or 0
        raw["late"] = {k: sum(v[m] for m in sorted(v)[-6:]) for k, v in by.items()}
    rv = T("hr_performance_reviews")
    if rv is not None:
        by = defaultdict(list)
        for r in rv:
            fa = todate(r.get("finalized_at"))
            if fa and fa <= asof and r.get("final_rating") in RATING:
                by[k_of(r)].append((str(r["cycle_id"]), RATING[r["final_rating"]]))
        for k, v in by.items():
            v.sort()
            if len(v) >= 2:
                raw["chg"][k] = v[-1][1] - v[-2][1]
    comp = T("hr_compensation_history")
    if comp is not None:
        for r in sorted(comp, key=lambda r: str(todate(r.get("effective_from")))):
            ef = todate(r.get("effective_from"))
            if ef and ef <= asof and r.get("change_pct") is not None:
                raw["raise"][k_of(r)] = round(float(r["change_pct"]), 1)
    pr = T("hr_promotion_reviews")
    if pr is not None:
        c = Counter(k_of(r) for r in pr if r.get("result") == "보류" and todate(r.get("decided_at"))
                    and todate(r["decided_at"]) <= asof)
        raw["defer"] = {k_of(e): c[k_of(e)] for e in emp}
    tr = T("hr_training_enrollments")
    if tr is not None:
        h = defaultdict(float)
        for r in tr:
            done = todate(r.get("completed_at"))
            if r.get("status") == "수료" and done and asof - timedelta(days=365) < done <= asof:
                h[k_of(r)] += r.get("hours") or 0
        raw["train"] = {k_of(e): h[k_of(e)] for e in emp}
    sv, qs, an = T("hr_surveys"), T("hr_survey_questions"), T("hr_survey_answers")
    if sv is not None and qs is not None and an is not None:
        closed = {r["survey_id"]: todate(r.get("closed_at")) for r in sv}
        valid = [s for s, c in closed.items() if c and c <= asof]
        if valid:
            latest = max(valid, key=lambda s: closed[s])
            likert = {r["question_id"] for r in qs if r["survey_id"] == latest and r["scale"] == "likert5"}
            acc = defaultdict(list)
            for r in an:
                if r["question_id"] in likert and r["value"] is not None:
                    acc[k_of(r)].append(r["value"])
            raw["sat"] = {k: round(sum(v) / len(v), 2) for k, v in acc.items()}

    ids = [k_of(e) for e in emp]
    ranks = {a: sorted(raw[a][k] for k in ids if k in raw[a]) for a in ("late", "defer", "train")}
    clip = lambda x: max(0.0, min(1.0, x))

    def risk(a, v):
        if v is None:
            return None
        if a == "chg":
            return clip(-v / 2)
        if a == "sat":
            hi = 10 if v > 5 else 5
            return clip((hi - v) / (hi - 1))
        if a == "raise":
            return clip((5 - v) / 5)
        vals = ranks[a]
        p = (bisect.bisect_left(vals, v) + bisect.bisect_right(vals, v)) / 2 / len(vals)
        return 1 - p if a == "train" else p

    out = []
    for k in ids:
        vals = [raw[a].get(k) for a, _, _ in AXES]
        out.append((vals, [risk(a, v) for (a, _, _), v in zip(AXES, vals)]))
    return out


def matches_score(risks, score):
    pairs = [(r, w) for r, (_, _, w) in zip(risks, AXES) if r is not None]
    return bool(pairs) and abs(sum(r * w for r, w in pairs) / sum(w for _, w in pairs) * 100 - float(score)) <= 0.15


# ---------------------------------------------------------------- 원본
def read_source(path, asof):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    emp = rows_of(wb, "v_employees_current")
    for need in ("employee_id", "org_unit_name"):
        if emp and need not in emp[0]:
            die(f"원본 v_employees_current에 '{need}' 열이 없습니다.")
    src_asofs = {d for d in (todate(e.get("as_of")) for e in emp) if d}
    att = rows_of(wb, "v_attendance_monthly", need=False)
    rev = rows_of(wb, "hr_performance_reviews", need=False)
    comp = rows_of(wb, "hr_compensation_history", need=False)
    # 점검용(메모리에만): 사번·이름 값
    chk_ids = {str(e["employee_id"]) for e in emp if e.get("employee_id") is not None}
    chk_names = set()
    if "hr_employees" in wb.sheetnames:
        for e in rows_of(wb, "hr_employees"):
            if e.get("name"):
                chk_names.add(str(e["name"]))
    for e in emp:
        if e.get("name"):
            chk_names.add(str(e["name"]))
    return emp, att, rev, comp, src_asofs, chk_ids, chk_names


def derive(emp, att, rev, comp, asof):
    """직원별 야근·평가·인상률·지각과 월별 야근. 기준일 이후 기록은 쓰지 않는다."""
    am = asof.strftime("%Y-%m")
    by_att = defaultdict(dict)
    months = set()
    if att is not None:
        for r in att:
            m = str(r["pay_month"])
            if m <= am:
                by_att[str(r["employee_id"])][m] = r
                months.add(m)
    months = sorted(months)
    last_rev = {}
    if rev is not None:
        for r in rev:
            fa = todate(r.get("finalized_at"))
            if r.get("status") == "확정" and fa and fa <= asof and r.get("final_rating") in RATING:
                k = str(r["employee_id"])
                if k not in last_rev or fa > last_rev[k][0]:
                    last_rev[k] = (fa, r["final_rating"])
    last_raise = {}
    if comp is not None:
        for r in comp:
            ef = todate(r.get("effective_from"))
            if ef and ef <= asof and r.get("change_pct") is not None:
                k = str(r["employee_id"])
                if k not in last_raise or ef > last_raise[k][0]:
                    last_raise[k] = (ef, float(r["change_pct"]))
    out = []
    for e in emp:
        k = str(e["employee_id"])
        a = by_att.get(k, {})
        ms = sorted(a)
        ot3 = mean([a[m].get("overtime_hours") for m in ms[-3:]]) if ms else None
        late6 = sum((a[m].get("late_count") or 0) for m in ms[-6:]) if ms else None
        monthly = [a[m].get("overtime_hours") if m in a else None for m in months]
        d = {"ot": r1(ot3), "late": late6, "otm": monthly}
        # 값이 없을 때의 사유(빈칸으로 두지 않는다)
        status = str(e.get("employment_status") or "")
        if att is None:
            d["ot_why"] = "원본에 근태 시트가 없어 표시할 수 없습니다"
        elif ot3 is None:
            d["ot_why"] = "휴직 중이라 근태 기록이 없습니다" if "휴직" in status else "기준일 이전 근태 기록이 없습니다"
        if rev is None:
            d["rt_why"] = "원본에 평가 시트가 없어 표시할 수 없습니다"
        elif k in last_rev:
            d["rt"] = last_rev[k][1]
            d["rtn"] = RATING[last_rev[k][1]]
        else:
            d["rt_why"] = "기준일 전에 확정된 평가가 없습니다(입사 직후 등)"
        if comp is None:
            d["rs_why"] = "원본에 보상 시트가 없어 표시할 수 없습니다"
        elif k in last_raise:
            d["rs"] = r1(last_raise[k][1])
        else:
            d["rs_why"] = "기준일 전 인상 이력이 없습니다(입사 후 인상 전 등)"
        out.append(d)
    return out, months


def build(args):
    summ, grades, emps, orgs = read_result(args.result)
    asof_s = str(summ.get("기준일", ""))[:10]
    asof = todate(asof_s)
    if not asof:
        die("결과 '요약' 시트에서 기준일을 읽지 못했습니다.")

    have_src = bool(args.source)
    emp_src = att = rev = comp = None
    chk_ids, chk_names, months, derived = set(), set(), [], None
    if have_src:
        emp_src, att, rev, comp, src_asofs, chk_ids, chk_names = read_source(args.source, asof)
        if not src_asofs:
            die("원본에서 기준일(v_employees_current의 as_of 열)을 읽지 못해 같은 달 자료인지 확인할 수 없습니다. "
                "기준일이 있는 원본을 넣거나 --source 없이 결과만으로 만드세요.")
        if src_asofs != {asof}:
            die(f"기준일이 다릅니다: 결과 {asof} · 원본 {', '.join(str(d) for d in sorted(src_asofs))} — 같은 달 원본인지 확인하세요.")
        if len(emp_src) < max(int(e["원본 행"]) for e in emps) - 1:
            die("결과의 원본 행이 원본 직원 수보다 큽니다. 같은 달 원본이 맞는지 확인하세요.")
        derived, months = derive(emp_src, att, rev, comp, asof)
        hexes = hexagon(args.source, emp_src, asof)

    # 부서 크기 -> 소규모 합침
    size = Counter(e["부서"] for e in emps)
    grp = lambda d: d if size[d] >= SMALL else SMALL_LABEL

    N = len(emps)
    # 결과에서 부서가 가려진 행은 원본에서도 5명 미만 부서여야 한다
    src_size = Counter(str(emp_src[int(e["원본 행"]) - 2].get("org_unit_name")) for e in emps) if have_src else Counter()
    hidden_names = {e["부서"] for e in emps if size[e["부서"]] < SMALL and e["부서"] != SMALL_LABEL}
    items = []
    for e in sorted(emps, key=lambda x: x["확인 순서"]):
        row = int(e["원본 행"])
        it = {"row": row, "dept": e["부서"], "grp": grp(e["부서"]), "grade": e["등급"],
              "score": e["확인 우선 점수"], "rank": e["확인 순서"],
              "factors": e.get("주요 요인") or "", "todo": e.get("HR 확인 사항") or ""}
        if have_src:
            s = emp_src[row - 2]
            real = str(s.get("org_unit_name"))
            if e["부서"] == SMALL_LABEL and src_size[real] < SMALL:
                hidden_names.add(real)          # 점검용(메모리에만): 공유용에 새면 안 되는 부서명
            elif real != str(e["부서"]):
                die(f"원본 행 {row}의 부서가 결과와 다릅니다(결과 {e['부서']} · 원본 {s.get('org_unit_name')}). "
                    "결과와 원본이 같은 달·같은 파일인지 확인하세요.")
            it.update(derived[row - 2])
            vals, risks = hexes[row - 2]
            if matches_score(risks, e["확인 우선 점수"]):
                it["hex"] = {"v": vals, "r": [None if x is None else round(x * 100) for x in risks]}
            else:
                it["hex_why"] = "결과의 점수 방식(지표·가중치)이 기본 6개 지표와 달라 육각형을 그리지 않습니다"
        else:
            why = "원본 인사데이터를 넣지 않아 표시할 수 없습니다"
            it.update({"hex_why": why, "ot_why": why, "rt_why": why, "rs_why": why, "otm": [], "late": None})
        items.append(it)

    # 전사 평균(필터와 무관하게 고정)
    def avg(k):
        return mean([i.get(k) for i in items])
    company = {"ot": r1(avg("ot")), "rt": r1(avg("rtn"), 2), "rs": r1(avg("rs")), "late": r1(avg("late"), 2)}
    mx = {"ot": max([i["ot"] for i in items if i.get("ot") is not None] or [1]),
          "rt": 5, "rs": max([i["rs"] for i in items if i.get("rs") is not None] or [1])}
    ctrend = [r1(mean([i["otm"][j] for i in items if i["otm"] and i["otm"][j] is not None])) for j in range(len(months))]

    cut10, cut25 = round(N * 0.10), round(N * 0.25)
    shared = {"summary": {k: str(v) for k, v in summ.items()}}
    notes = {
        "asof": asof_s, "months": months, "n": N,
        "grades": {g: int(grades.get(g, sum(1 for i in items if i["grade"] == g))) for g in ("상", "중", "하")},
        "company": company, "max": mx, "ctrend": ctrend,
        "statuses": ["미확인", "면담 예정", "면담 완료", "조치 중"],
        "validation": str(summ.get("검증 상태", "검증 상태가 결과에 없습니다")),
        "meaning": str(summ.get("점수의 의미", "이 점수는 퇴사 확률(%)이 아니라 HR이 먼저 확인해야 할 순서를 나타냅니다.")),
        "limit": str(summ.get("한계", "")),
        "weights": read_md_weights(args.result),
        "have_src": have_src, "small": SMALL_LABEL,
        "orgs": [{"name": o["조직"], "n": o["인원"], "top": o["상 인원"], "ratio": o["상 비율(%)"], "grade": o["조직 등급"]}
                 for o in (orgs or []) if o.get("조직")],
    }

    # ---- 내부용
    hex_avg = [r1(mean([i["hex"]["r"][j] for i in items if i.get("hex")]), 0) for j in range(len(AXES))]
    internal = dict(notes, mode="internal", emps=items, axes=[a[1] for a in AXES], hex_avg=hex_avg)

    # ---- 공유용: 가명 ID, 점수 숫자 없음, 구간만
    order = list(range(N))
    for i in range(N - 1, 0, -1):               # 암호학적 난수로 섞기(실행마다 달라진다)
        j = secrets.randbelow(i + 1)
        order[i], order[j] = order[j], order[i]
    n_small = sum(1 for i in items if i["grp"] == SMALL_LABEL)
    small_why = "5명 미만 부서라 표시하지 않습니다"
    sh_emps = []
    for pos, it in zip(order, items):
        band = "t10" if it["rank"] <= cut10 else "t25" if it["rank"] <= cut25 else "etc"
        def rel(v, k):
            c = company[k if k != "rt" else "rt"]
            if v is None or c is None:
                return None
            return 1 if v > c else -1 if v < c else 0
        rec = {
            "id": f"E-{pos + 1:03d}", "dept": it["grp"], "grade": it["grade"], "band": band,
            "factors": it["factors"],
            "cmp": {"ot": rel(it.get("ot"), "ot"), "rt": rel(it.get("rtn"), "rt"), "rs": rel(it.get("rs"), "rs")},
            "ot_why": it.get("ot_why"), "rt_why": it.get("rt_why"), "rs_why": it.get("rs_why"),
        }
        # 공유용 육각형: 정확한 값이 아니라 3단계(1 낮음·2 보통·3 높음)로만. 원본과 맞춰 볼 수 없게 한다
        lvl = lambda r: None if r is None else 3 if r >= 67 else 2 if r >= 34 else 1
        if it.get("hex"):
            rec["hx"] = [lvl(r) for r in it["hex"]["r"]]
        else:
            rec["hx"] = [None] * len(AXES); rec["hx_why"] = it.get("hex_why") or "표시할 수 없습니다"
        if it["grp"] == SMALL_LABEL:            # 소규모 부서는 직원별 비교도 가린다
            rec["hx"] = [None] * len(AXES); rec["hx_why"] = small_why
            rec["cmp"] = {"ot": None, "rt": None, "rs": None}
            rec.update(ot_why=small_why, rt_why=small_why, rs_why=small_why)
            if n_small < SMALL:                 # 합쳐도 5명 미만이면 주요 요인까지 가린다
                rec["factors"] = "(5명 미만이라 표시 안 함)"
        sh_emps.append(rec)
    sh_emps.sort(key=lambda x: ("상중하".index(x["grade"]), x["id"]))

    # 공유용 부서 단위 집계(부서 전체 값)
    gstat = {}
    for g in sorted({i["grp"] for i in items}):
        mem = [i for i in items if i["grp"] == g]
        if len(mem) < SMALL:
            gstat[g] = {"n": len(mem), "hidden": True}
            continue
        gstat[g] = {
            "n": len(mem), "ot": r1(mean([i.get("ot") for i in mem])), "rt": r1(mean([i.get("rtn") for i in mem]), 2),
            "rs": r1(mean([i.get("rs") for i in mem])), "late": r1(mean([i.get("late") for i in mem]), 2),
            "trend": [r1(mean([i["otm"][j] for i in mem if i["otm"] and i["otm"][j] is not None])) for j in range(len(months))],
        }
        gstat[g]["org"] = next((o["grade"] for o in notes["orgs"] if o["name"] == g), None)
    share = dict(notes, mode="share", emps=sh_emps, grps=gstat, axes=[a[1] for a in AXES])
    share.pop("orgs", None)
    return internal, share, chk_ids, chk_names, sorted(hidden_names)


def render(data):
    tpl = open(TEMPLATE, encoding="utf-8").read()
    js = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    js = js.replace("</", "<\\/").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    if "__DATA__" not in tpl:
        die("템플릿에 __DATA__ 자리가 없습니다.")
    return tpl.replace("__DATA__", js)


def privacy_check(p_int, p_sh, share_data, chk_ids, chk_names, size_small_names):
    """실패 사유 목록을 돌려준다(빈 목록이면 통과)."""
    fails = []
    tok = lambda t: set(re.findall(r"[0-9A-Za-z가-힣]+", t))
    for label, p in (("내부용", p_int), ("공유용", p_sh)):
        t = open(p, encoding="utf-8").read()
        hit = (chk_ids | chk_names) & tok(t)
        if hit:
            fails.append(f"{label} HTML에서 사번·이름 값 {len(hit)}개 발견")
        if re.search(r"(?:src|href)\s*=\s*[\"']\s*(?:https?:)?//", t, re.I) or re.search(r"(?:@import|url\()\s*[\"']?\s*(?:https?:)?//", t, re.I) \
                or re.search(r"<(?:script|link|img|iframe)[^>]+(?:src|href)=[\"']https?:", t, re.I):
            fails.append(f"{label} HTML에 외부 주소를 불러오는 코드가 있음")
    # 공유용 구조 검사
    bad_keys = {"hex", "row", "score", "rank", "dept_real", "todo", "otm", "ot", "rt", "rtn", "rs", "late"}
    for e in share_data["emps"]:
        if bad_keys & set(e):
            fails.append("공유용 직원 데이터에 원본 행·점수·정확한 값 필드가 있음: " + ",".join(sorted(bad_keys & set(e))))
            break
    if any(v not in (None, 1, 2, 3) for e in share_data["emps"] for v in e["hx"]):
        fails.append("공유용 육각형에 3단계 밖의 정확한 값이 있음")
    small = [e for e in share_data["emps"] if e["dept"] == SMALL_LABEL]
    if any(v is not None for e in small for v in e["cmp"].values()):
        fails.append("공유용에 5명 미만 부서 직원의 비교 값이 있음")
    if 0 < len(small) < SMALL and any(e["factors"] != "(5명 미만이라 표시 안 함)" for e in small):
        fails.append("공유용에 5명 미만 직원의 주요 요인이 있음")
    t = open(p_sh, encoding="utf-8").read()
    for name in size_small_names:
        if name in t:
            fails.append(f"공유용에 5명 미만 부서명 '{name}'이 있음")
    return fails


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--result", required=True, help="hr-risk 결과 엑셀 (퇴직위험_결과_YYYYMM.xlsx)")
    ap.add_argument("--source", help="같은 달 원본 인사데이터 엑셀(없으면 근거 값 영역은 사유 표시)")
    ap.add_argument("--out", default=os.path.join(os.path.dirname(HERE), "출력"), help="출력 폴더")
    a = ap.parse_args()
    global OUT_DIR
    OUT_DIR = a.out
    if not os.path.exists(a.result):
        die(f"결과 파일이 없습니다: {a.result}")
    if a.source and not os.path.exists(a.source):
        die(f"원본 파일이 없습니다: {a.source}")
    internal, share, ids, names, small_names = build(a)

    os.makedirs(a.out, exist_ok=True)
    p_int, p_sh = os.path.join(a.out, "dashboard.html"), os.path.join(a.out, "dashboard_share.html")
    open(p_int, "w", encoding="utf-8").write(render(internal))
    open(p_sh, "w", encoding="utf-8").write(render(share))

    # small_names: 5명 미만 부서의 실제 부서명이 공유용에 새지 않았는지 대조
    fails = privacy_check(p_int, p_sh, share, ids, names, small_names)
    if fails:
        for p in (p_int, p_sh):
            os.remove(p)
        die("개인정보·구조 점검 실패 — 두 HTML을 지우고 멈춥니다:\n  - " + "\n  - ".join(fails))
    chk = f"사번 {len(ids)}·이름 {len(names)}개 대조 0건" if (ids or names) else "원본이 없어 사번·이름 대조 값 없음(데이터에도 없음)"
    print(f"기준일 {internal['asof']} · 직원 {internal['n']}명 · 월 {len(internal['months'])}개")
    print(f"내부용 {p_int}\n공유용 {p_sh}")
    drawn = sum(1 for e in internal["emps"] if e.get("hex"))
    print(f"육각형 상세: {drawn}/{internal['n']}명 (결과 점수와 일치하는 직원만 표시)")
    print(f"점검 통과: {chk}, 공유용 구조 검사 통과, 외부 주소 0건")


if __name__ == "__main__":
    main()
