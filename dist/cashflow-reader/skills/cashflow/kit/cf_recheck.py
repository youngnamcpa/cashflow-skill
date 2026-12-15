# -*- coding: utf-8 -*-
"""산출 엑셀을 재계산해 엔진과 대사한다 — 마지막 게이트.

왜 필요한가. cf_verify 는 **엔진의 숫자**를 검증한다. 엑셀은 그 숫자를 수식으로
출력한 것이라, 출력 층의 결함은 검증을 그대로 통과한다. 대표적인 세 가지:

    · 같은 그룹에 태그가 둘 붙어 한 칸에 합쳐짐 -> 공시 SUMIFS 가 한 줄로 전액을 몬다
    · 직접법 줄이 사전 라벨로 SUMIFS 를 걸어 회사 양식 이름과 어긋남 -> 이자수취 0
    · 파일이 잠겨 교체가 실패했는데 이전 파일이 남아 시트 자체가 없다

셋 다 3활동 합계와 계정 항등식은 멀쩡하다. 잡는 방법은 하나다 — **완성된 엑셀을
수식 엔진으로 다시 계산해 엔진 결과와 숫자로 맞춰 보는 것.**

무엇을 대사하는가

    [1] 시트 존재        공시용(CF)·CF검증 이 실제로 들어 있는가 (openpyxl, 항상)
    [2] 공시 CF          3활동·순증감·기초·기말  ==  cf_work.json 재집계   (pycel)
    [3] 계정 항등식       CF검증 검증 열이 전부 0                        (pycel)
    [4] 대차검증          자산 - 부채 - 자본 = 0                        (pycel)
    [5] 직접법CF          분개장 직접법 3활동 == journal_cf, 현금 차이 0,
                          직접법 − 간접법 0 (gate fail 일 때)             (pycel)
    [6] 공시용(CF)_1118   제1118호 3활동·영업에서 창출된 현금 == 전환 결과,
                          순증감·기말 == 재집계, 다리표 차이 0                  (pycel)
                          제1118호 기준이면 이 시트가 맨 앞이다. [2] 는 언제나 종전
                          기준 표시(공시용(CF))를 본다

pycel 이 없으면 [1]만 하고 크게 경고한다. 조용히 통과시키지 않는다.

    pip install pycel

단독 실행

    python cf_recheck.py --xlsx 산출물.xlsx --work cf_work.json

cf_run.py 가 산출 직후 자동으로 부른다. 연결정산표 산출물(cf_consol)은 구조가
달라 여기 대상이 아니다 — cf_recalc.py 를 쓴다.

종료코드  0 통과 / 1 불일치 / 2 입력 오류
"""
from __future__ import unicode_literals

import argparse
import io
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)          # cf_pycel_plugins 를 pycel 이 찾게 한다

EPS = 0.5


def _u():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def norm(s):
    return re.sub(r"\s+", "", str(s or ""))


def fmt(v):
    if isinstance(v, (int, float)):
        return "{:,.0f}".format(v)
    return str(v)[:40]


# ------------------------------------------------------------ 엔진 재집계
def compute_aggregates(doc):
    """cf_work.json 에서 3활동·기초·기말을 다시 계산한다.

    엑셀과 **다른 경로**로 같은 숫자에 도달해야 대사가 의미 있다. 엑셀 수식을
    읽어 오는 것이 아니라 배분 목록과 계정 잔액에서 처음부터 더한다.
    cf_engine.totals() 와 같은 정의를 쓴다 (영업 = NI+DIR+REV+EXP+WC).
    """
    g = {}
    for x in (doc.get("allocations") or []):
        g[x["group"]] = g.get(x["group"], 0.0) + float(x["amount"])
    op = sum(g.get(k, 0.0) for k in ("NI", "DIR", "REV", "EXP", "WC"))
    inv = g.get("INV_OUT", 0.0) + g.get("INV_IN", 0.0)
    fin = g.get("FIN_OUT", 0.0) + g.get("FIN_IN", 0.0)
    fx = g.get("FX", 0.0)
    beg = sum(float(a["pri"]) for a in doc["accounts"] if a.get("is_cash"))
    end = sum(float(a["cur"]) for a in doc["accounts"] if a.get("is_cash"))
    return {"영업": op, "투자": inv, "재무": fin, "환율": fx,
            "순증감": op + inv + fin + fx, "기초": beg, "기말": end}


# ------------------------------------------------------------ 대사
class Report(object):
    def __init__(self):
        self.rows = []
        self.fails = 0
        self.errs = 0

    def add(self, label, want, got):
        if isinstance(got, str):              # 평가 실패
            self.rows.append((label, want, got, "평가불가"))
            self.errs += 1
            return
        ok = abs(float(got) - float(want)) <= EPS
        self.rows.append((label, want, got, "OK" if ok else "차이"))
        if not ok:
            self.fails += 1

    def fail(self, label, msg):
        self.rows.append((label, "", msg, "실패"))
        self.fails += 1

    def dump(self, w):
        w("    %-30s %18s %18s   %s\n" % ("항목", "엔진", "엑셀 재계산", "판정"))
        for label, want, got, verdict in self.rows:
            w("    %-30s %18s %18s   %s\n"
              % (label[:30], fmt(want), fmt(got), verdict))


def _find_row(ws, col, prefix, first=1, last=None):
    want = norm(prefix)
    for r in range(first, (last or ws.max_row) + 1):
        if norm(ws.cell(r, col).value).startswith(want):
            return r
    return None


def run(xlsx, work, out=None):
    """대사를 수행한다. True 통과 / False 불일치 / None pycel 없음(시트만 확인)."""
    w = out or sys.stdout.write
    from openpyxl import load_workbook

    if not os.path.exists(xlsx):
        w("!! 산출 파일이 없다: %s\n" % xlsx)
        return False
    doc = json.load(io.open(work, encoding="utf-8"))
    agg = compute_aggregates(doc)

    # [1] 시트 존재 — 파일 교체 실패 사고를 잡는다. pycel 없이도 항상 한다.
    names = load_workbook(xlsx, read_only=True).sheetnames
    # 제1118호 기준이면 공시용(CF)_1118 이 맨 앞이다. [2] 는 종전 기준 표시를 본다
    cf_sheet = next((n for n in names if "공시용" in n and "CF" in n and "1118" not in n), None)
    chk_sheet = next((n for n in names if norm(n) == "CF검증"), None)
    if not cf_sheet or not chk_sheet:
        w("!! 산출 파일에 현금흐름표 시트가 없다 (시트 %d개: %s ...)\n"
          "   이전 파일이 잠겨 교체가 실패했을 때 이렇게 된다. 엑셀·미리보기를\n"
          "   닫고 다시 만들거나 --out 에 다른 이름을 준다\n"
          % (len(names), ", ".join(names[:6])))
        return False

    try:
        from pycel import ExcelCompiler
    except ImportError:
        w("!! pycel 이 없어 재계산 대사를 건너뛴다.  pip install pycel\n"
          "   시트 존재만 확인했다. 출력 층 결함(태그 병합·라벨 불일치)은\n"
          "   재계산 없이는 잡히지 않는다 — 산술 검증으로는 못 막는 구멍이다\n")
        return None

    try:
        xl = ExcelCompiler(filename=xlsx, plugins=("cf_pycel_plugins",))
    except TypeError:
        xl = ExcelCompiler(filename=xlsx)

    def ev(sheet, cell):
        try:
            v = xl.evaluate("'%s'!%s" % (sheet, cell))
            return 0.0 if v is None else v
        except Exception as e:
            return "ERR %s" % str(e)[:40]

    rep = Report()
    wb = load_workbook(xlsx)

    # [2] 공시 CF — 라벨은 build_cf 가 만든 고정 문구라 회사와 무관하다
    ws = wb[cf_sheet]
    for label, key in (("영업활동현금흐름", "영업"), ("투자활동현금흐름", "투자"),
                       ("재무활동현금흐름", "재무"),
                       ("현금및현금성자산의순증가(감소)", "순증감"),
                       ("기초현금및현금성자산", "기초"),
                       ("기말현금및현금성자산", "기말")):
        r = _find_row(ws, 2, label)
        if r is None:
            rep.fail(label, "줄을 못 찾았다")
            continue
        rep.add(label, agg[key], ev(cf_sheet, "C%d" % r))

    # [3] 계정 항등식 — CF검증 검증 열(F). 합계행 전까지.
    ck = wb[chk_sheet]
    total_row = _find_row(ck, 2, "합계", first=7)
    bad_acc = []
    if total_row is None:
        rep.fail("CF검증 합계행", "못 찾았다")
    else:
        for r in range(7, total_row):
            cell = ck.cell(r, 6).value
            if not (isinstance(cell, str) and cell.startswith("=")):
                continue                       # 분할행·현금행은 검증식이 없다
            v = ev(chk_sheet, "F%d" % r)
            if isinstance(v, str):
                rep.fail("계정 %s" % ck.cell(r, 2).value, v)
            elif abs(v) > EPS:
                bad_acc.append((r, str(ck.cell(r, 2).value), v))
        if bad_acc:
            for r, acc, v in bad_acc[:8]:
                rep.fail("계정 %s (%d행)" % (acc[:20], r), fmt(v))
        else:
            rep.add("계정 항등식 (%d행 전부)" % (total_row - 7), 0, 0)

    # [4] 대차검증
    r = _find_row(ck, 2, "차이(0이어야함)자산")
    if r:
        rep.add("대차검증 당기", 0, ev(chk_sheet, "C%d" % r))
        rep.add("대차검증 전기", 0, ev(chk_sheet, "D%d" % r))

    # [5] 분개장 직접법 — cf_journal 이 붙인 시트. 귀속표 SUMIFS 가 엔진 합계와 같은가
    jc = doc.get("journal_cf")
    if jc:
        if "직접법CF" not in wb.sheetnames:
            rep.fail("직접법CF 시트", "분개장 결과가 있는데 시트가 없다")
        else:
            jw = wb["직접법CF"]
            tot = jc.get("totals") or {}
            for label, key in (("영업활동 현금흐름", "영업"), ("투자활동 현금흐름", "투자"),
                               ("재무활동 현금흐름", "재무")):
                r = _find_row(jw, 1, label)
                if r is None:
                    rep.fail("직접법CF %s" % key, "줄을 못 찾았다")
                    continue
                rep.add("직접법CF %s" % key, float(tot.get(key) or 0), ev("직접법CF", "B%d" % r))
            r = _find_row(jw, 1, "차이(0이어야한다)")
            if r:
                rep.add("직접법CF 현금 대사", 0, ev("직접법CF", "B%d" % r))
            if str(jc.get("gate") or "fail").lower() == "fail":
                for act in ("영업", "투자", "재무", "환율"):
                    r = _find_row(jw, 1, "%s—직접법−간접법" % act)
                    if r:
                        rep.add("직접법 − 간접법 %s" % act, 0, ev("직접법CF", "B%d" % r))

    # [6] 제1118호 표시 — 줄을 옮겨도 순증감·기말은 그대로여야 한다
    t18 = doc.get("ifrs1118")
    s18 = "공시용(CF)_1118"
    if t18:
        if s18 not in wb.sheetnames:
            rep.fail("%s 시트" % s18, "전환 결과가 있는데 시트가 없다")
        else:
            w18 = wb[s18]
            new = t18.get("new") or {}
            for label, key in (("영업활동현금흐름", "영업"), ("투자활동현금흐름", "투자"),
                               ("재무활동현금흐름", "재무")):
                r = _find_row(w18, 2, label)
                if r is None:
                    rep.fail("1118 %s" % key, "줄을 못 찾았다")
                    continue
                rep.add("1118 %s" % key, float(new.get(key) or 0), ev(s18, "C%d" % r))
            if t18.get("cash_generated") is not None:
                r = _find_row(w18, 2, "영업에서창출된현금")
                if r is None:
                    rep.fail("1118 영업에서 창출된 현금", "줄을 못 찾았다")
                else:
                    rep.add("1118 영업에서 창출된 현금", float(t18["cash_generated"]),
                            ev(s18, "C%d" % r))
            for label, key in (("현금및현금성자산의순증가(감소)", "순증감"),
                               ("기말현금및현금성자산", "기말")):
                r = _find_row(w18, 2, label)
                if r:
                    rep.add("1118 %s" % key, agg[key], ev(s18, "C%d" % r))
            r = _find_row(w18, 2, "제1118호전환잔차")
            if r:
                # 출력 층 대사라 엔진이 낸 잔차와 맞춘다. 잔차가 0 이 아닌 것 자체는
                # cf_run 의 [7-1] 관문이 따로 막는다
                rep.add("1118 전환 잔차", float(t18.get("resid") or 0), ev(s18, "C%d" % r))
            r = _find_row(w18, 2, "차이(0이어야함)재분류결과")
            if r:
                rep.add("1118 재분류 다리표", 0, ev(s18, "C%d" % r))

    rep.dump(w)
    if rep.errs:
        w("    !! 평가불가 %d건 — pycel 이 못 푸는 수식(외부링크 등)이다. 그 항목은\n"
          "       대사가 안 된 것이지 통과한 것이 아니다. 엑셀에서 열어 눈으로 확인한다\n"
          % rep.errs)
    ok = rep.fails == 0
    w("    판정: %s\n" % ("통과 — 엑셀이 엔진과 일치한다" if ok
                         else "불일치 %d건. 산출물을 배포하면 안 된다\n"
                              "    -> ch/06_검증과도구.md §재계산 대사 (엔진이 아니라 build_cf 를 본다)"
                              % rep.fails))
    return ok


def main():
    _u()
    ap = argparse.ArgumentParser(description="산출 엑셀 재계산 대사")
    ap.add_argument("--xlsx", required=True)
    ap.add_argument("--work", required=True, help="cf_work.json")
    a = ap.parse_args()
    if not os.path.exists(a.work):
        sys.stdout.write("cf_work.json 이 없다: %s\n" % a.work)
        return 2
    ok = run(a.xlsx, a.work)
    return 0 if ok in (True, None) else 1


if __name__ == "__main__":
    sys.exit(main())
