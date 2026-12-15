"""examples/ 와 tests/cases/ 의 가상회사 사례를 독자판 키트로 다시 돌려 기준값과 원 단위로 맞춘다.

    python tests/run_examples.py            # 사례 전부
    python tests/run_examples.py 한빛코어_별도

저장소 루트 어디서 불러도 된다. 산출물은 임시 폴더에 만들고 지운다(--keep 이면 남긴다).
종료코드 0 = 전부 일치. 키트(.py)를 고친 뒤에는 이것부터 돌린다.

각 사례의 case.json:
  expected          종전 기준 활동 합계 (영업·투자·재무·환율·기초·기말) — 연결은 공시 줄 이름
  expected_journal  분개장 직접법 활동 합계
  expected_1118     제1118호 전환 (영업이익·영업에서창출된현금·영업·투자·재무·잔차)
  map_patch         cf_map 칸을 바꿔 돌린다 (예: {"meta": {"gaap": "kifrs1118"}})
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KIT = os.path.join(ROOT, "dist", "cashflow-reader", "skills", "cashflow", "kit")
EX = os.path.join(ROOT, "examples")
CASES = os.path.join(ROOT, "tests", "cases")   # 시험 사례 (책 실습자료가 아닌 가상 회사)

OP = ("NI", "DIR", "REV", "EXP", "WC")
INV = ("INV_OUT", "INV_IN")
FIN = ("FIN_OUT", "FIN_IN")


def run(cmd, cwd):
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    p = subprocess.run(cmd, cwd=cwd, env=env, capture_output=True)
    out = p.stdout.decode("utf-8", "replace") + p.stderr.decode("utf-8", "replace")
    return p.returncode, out


def num(s):
    return float(s.replace(",", ""))


def activity_totals(work):
    t = {"영업": 0.0, "투자": 0.0, "재무": 0.0, "환율": 0.0}
    for a in work["allocations"]:
        g, amt = a.get("group"), a.get("amount") or 0.0
        if g in OP:
            t["영업"] += amt
        elif g in INV:
            t["투자"] += amt
        elif g in FIN:
            t["재무"] += amt
        elif g == "FX":
            t["환율"] += amt
    cash = [x for x in work["accounts"] if x.get("is_cash")]
    t["기초"] = sum(x["pri"] for x in cash)
    t["기말"] = sum(x["cur"] for x in cash)
    return t


def compare(label, want, got, errs):
    for k, v in (want or {}).items():
        g = got.get(k)
        if g is None:
            errs.append("%s [%s] 산출값을 못 찾았다 (기준 %s)" % (label, k, format(v, ",.0f")))
        elif abs(g - v) > 0.5:
            errs.append("%s [%s] 기준 %s / 산출 %s / 차이 %s"
                        % (label, k, format(v, ",.0f"), format(g, ",.0f"), format(g - v, ",.0f")))


def case_single(d, case, tmp):
    errs = []
    if case.get("prepare"):
        # 정산표·cf_map 을 키트 도구로 먼저 만드는 사례. 사례 폴더를 복사해 거기서 만든다
        work = os.path.join(tmp, "case")
        shutil.copytree(d, work)
        args = [x.replace("{ROOT}", ROOT) for x in case["prepare"]]
        rc, plog = run([sys.executable, os.path.join(KIT, args[0])] + args[1:], work)
        if rc != 0:
            return ["준비(%s) 종료코드 %d\n%s" % (args[0], rc, plog[-1500:])], plog
        d = work
    if case.get("map_patch"):
        # cf_map 의 일부 칸을 바꿔 돌리는 사례 (예: meta.gaap 을 kifrs1118 로)
        if not case.get("prepare"):
            work = os.path.join(tmp, "case")
            shutil.copytree(d, work)
            d = work
        mp = os.path.join(d, case["map"])
        m = json.load(open(mp, encoding="utf-8"))
        for k, v in case["map_patch"].items():
            if isinstance(v, dict):
                m.setdefault(k, {}).update(v)
            else:
                m[k] = v
        with open(mp, "w", encoding="utf-8") as f:
            json.dump(m, f, ensure_ascii=False, indent=1)
    out = os.path.join(tmp, "out.xlsx")
    cmd = [sys.executable, os.path.join(KIT, "cf_run.py"),
           "--map", os.path.join(d, case["map"]), "--out", out, "--gate", "strict"]
    for a in case.get("allocs") or []:
        cmd += ["--alloc", os.path.join(d, a)]
    if case.get("basis"):
        cmd += ["--basis", case["basis"]]
    cmd += [x.replace("{ROOT}", ROOT) for x in (case.get("extra_args") or [])]
    rc, log = run(cmd, tmp)
    if rc != 0:
        return ["cf_run 종료코드 %d\n%s" % (rc, log[-1500:])], log
    for want in case.get("expect_log") or []:
        if want not in log:
            errs.append("실행 기록에 '%s' 가 없다" % want)
    work_path = os.path.join(tmp, "cf_work.json")
    if not os.path.exists(work_path):
        return ["cf_work.json 이 안 생겼다"], log
    work = json.load(open(work_path, encoding="utf-8"))
    compare("종전", case.get("expected"), activity_totals(work), errs)
    if case.get("expected_journal"):
        jt = (work.get("journal_cf") or {}).get("totals") or {}
        compare("분개장", case["expected_journal"], jt, errs)
    if case.get("expected_1118"):
        c = work.get("ifrs1118") or {}
        got = dict(c.get("new") or {})
        got.update({"영업이익": c.get("o_used"), "영업에서창출된현금": c.get("cash_generated"),
                    "잔차": c.get("resid")})
        compare("1118", case["expected_1118"], got, errs)
    if "[7]" in log and "pycel 이 없어" not in log and "판정: 통과 — 엑셀이 엔진과 일치한다" not in log:
        errs.append("[7] 재계산 대사가 통과하지 않았다")
    return errs, log


def case_consol(d, case, tmp):
    errs = []
    out = os.path.join(tmp, "out.xlsx")
    cmd = [sys.executable, os.path.join(KIT, "cf_consol.py"),
           "--xlsx", os.path.join(d, case["xlsx"]), "--cons", os.path.join(d, case["cons"]),
           "--out", out]
    if case.get("basis"):
        cmd += ["--basis", case["basis"]]
    rc, log = run(cmd, tmp)
    if rc != 0:
        return ["cf_consol 종료코드 %d\n%s" % (rc, log[-1500:])], log
    got = {}
    for k in (case.get("expected") or {}):
        m = re.search(r"^\s*%s\s+(-?[\d,]+)" % re.escape(k), log, re.M)
        if m:
            got[k] = num(m.group(1))
    compare("연결", case.get("expected"), got, errs)
    g1118 = {}
    for m in re.finditer(r"^\s*1118:(\S+)\s+(-?[\d,]+)", log, re.M):
        g1118[m.group(1)] = num(m.group(2))
    compare("1118", case.get("expected_1118"), g1118, errs)
    return errs, log


def main(argv):
    keep = "--keep" in argv
    names = [a for a in argv if not a.startswith("--")]
    cases = []
    for base in (EX, CASES):
        if os.path.isdir(base):
            cases += [(n, os.path.join(base, n)) for n in sorted(os.listdir(base))
                      if os.path.exists(os.path.join(base, n, "case.json"))]
    if names:
        cases = [c for c in cases if c[0] in names]
    bad = 0
    no_pycel = 0
    for n, d in cases:
        case = json.load(open(os.path.join(d, "case.json"), encoding="utf-8"))
        if case.get("enabled") is False:
            print("건너뜀  %s" % n)
            continue
        tmp = tempfile.mkdtemp(prefix="cf_ex_")
        try:
            fn = case_consol if case.get("kind") == "consol" else case_single
            errs, log = fn(d, case, tmp)
            if "pycel 이 없어" in (log or ""):
                no_pycel += 1
            if errs:
                bad += 1
                print("불일치  %s" % n)
                for e in errs:
                    print("    " + e)
            else:
                print("일치    %s" % n)
            if keep:
                print("    산출: %s" % tmp)
        finally:
            if not keep:
                shutil.rmtree(tmp, ignore_errors=True)
    print("사례 %d건, 불일치 %d건" % (len(cases), bad))
    if no_pycel:
        print("!! pycel 이 없어 %d건에서 [7] 재계산 대사를 건너뛰었다. 산출 엑셀의 수식 층(공시용(CF) 줄 구성 등)은\n"
              "   확인하지 않은 것이다. pip install pycel 뒤 다시 돌린다" % no_pycel)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
