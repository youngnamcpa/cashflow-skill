# -*- coding: utf-8 -*-
"""순액 뒤에 숨은 총액을 찾는다.

왜 필요한가
    현금흐름표는 총액으로 적는다. 그런데 정산표는 잔액 증감만 보여 준다.
    잔액이 조금밖에 안 움직인 계정도 원장에서는 크게 들어오고 크게 나갔을 수
    있다. 그 안에 **비현금 대체**가 섞여 있으면 순액으로 처리한 순간 총액이
    사라지고, 활동 사이의 분류도 함께 틀어진다.

    이 오류는 **모든 산술 검증을 통과한다.**

        계정별 항등식 E + Σ배분 = 0   순액으로도 닫힌다
        3활동 = 현금증감              두 활동이 서로 상쇄되면 그대로다
        손익계산서 대사               손익 항목이 아니면 걸리지 않는다

    예: 보증금 잔액 증감이 1,000,000 뿐이라 소액으로 보고 순액으로 넘겼다.
    그런데 원장 총액은 차변 50,000,000 / 대변 49,000,000 이고, 그 안에 공모주
    청약증거금이 주식으로 전환된 10,000,000 이 들어 있다. 맞는 표시는 총액
    11,000,000 을 투자활동에 세우고 대체분을 따로 빼는 것이다. 순액으로 두면
    활동별 금액이 10,000,000 씩 어긋나지만 합계는 같아 어떤 게이트도 울리지
    않는다.

무엇을 보는가
    [1] 계정별원장에서 계정마다 총차변·총대변을 세고, 잔액 증감과 견준다
    [2] **원장에는 있는데 정산표에 계정이 없는 것**을 찾는다. 당기 중에 사고
        당기 중에 팔면 기말 잔액이 0 이라 정산표에 줄이 서지 않는다. 계정이
        없으니 어떤 검증에도 안 걸린다 — 사각지대다

        숨은 총액 = min(총차변, 총대변)

    이 값이 크면 그 계정은 들어오고 나간 것이 서로 지워진 것이다. 순액으로
    적어도 되는지, 총액으로 갈라야 하는지, 그 안에 비현금 대체가 있는지를
    **사람이 봐야 한다.** 이 도구는 판단하지 않고 자리만 짚는다.

    운전자본 계정(매출채권·매입채무 같은 것)은 순액이 정상이다. 기준서도
    회전이 빠른 항목은 순액을 허용한다 (제1007호 22~24). 그래서 이 도구는
    막지 않고 알리기만 한다.

실행

    python cf_gross.py --ledger 계정별원장.xlsx --work cf_work.json
    python cf_gross.py --ledger 계정별원장.xlsx --work cf_work.json --min 50000000

종료코드
    0 항상 (알림 전용. 진행을 막지 않는다)
"""
from __future__ import unicode_literals

import argparse
import io
import json
import os
import re
import sys

def _utf8_stdout():
    enc = (getattr(sys.stdout, "encoding", "") or "").lower().replace("-", "")
    if enc == "utf8":
        return
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        try:
            sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8",
                                          errors="replace")
        except Exception:
            pass


_utf8_stdout()
W = sys.stdout.write

#: 원장 머리글에서 찾을 이름들. 회사마다 조금씩 다르다
HEAD = {"code": ("계정코드", "코드"), "name": ("계정명", "계정과목"),
        "dr": ("차변",), "cr": ("대변",), "memo": ("적요", "적요란")}
#: 기초 잔액 줄. 총액에 넣으면 안 된다
OPENING = ("전기이월", "전기 이 월", "이월")


def norm(s):
    s = re.sub(r"^\[\d+\]", "", str(s or ""))
    return re.sub(r"[\s()\-_/]", "", s).lower()


def to_num(v):
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.replace(",", "").strip() or 0)
        except ValueError:
            return 0.0
    return 0.0


def read_ledger(path, sheet=None):
    """계정별원장에서 계정마다 총차변·총대변을 센다."""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    rows = ws.iter_rows(values_only=True)
    col = {}
    for _ in range(8):                       # 머리글은 위쪽 몇 줄 안에 있다
        try:
            r = next(rows)
        except StopIteration:
            break
        for i, v in enumerate(r):
            for key, names in HEAD.items():
                if key in col:
                    continue
                if isinstance(v, str) and any(n in v for n in names):
                    col[key] = i
        if "name" in col and "dr" in col and "cr" in col:
            break
    for k in ("name", "dr", "cr"):
        if k not in col:
            raise SystemExit("원장에서 %s 열을 못 찾았다. 머리글을 확인한다" % k)

    out = {}
    for r in rows:
        if not r:
            continue
        nm = r[col["name"]] if col["name"] < len(r) else None
        if nm is None or str(nm).strip() == "":
            continue
        k_ = str(nm).replace(" ", "")
        if k_ in ("합계", "소계", "총계", "계", "누계") or k_.endswith(("합계", "소계", "총계")):
            continue                          # 원장의 합계 행은 계정이 아니다
        memo = str(r[col["memo"]] or "") if col.get("memo", 99) < len(r) else ""
        if any(k in memo.replace(" ", "") for k in OPENING):
            continue                          # 전기이월은 흐름이 아니다
        e = out.setdefault(str(nm).strip(), {"dr": 0.0, "cr": 0.0, "n": 0})
        e["dr"] += to_num(r[col["dr"]] if col["dr"] < len(r) else 0)
        e["cr"] += to_num(r[col["cr"]] if col["cr"] < len(r) else 0)
        e["n"] += 1
    wb.close()
    return out


def main():
    ap = argparse.ArgumentParser(
        description="순액 뒤에 숨은 총액을 찾아 알린다 (판단하지 않는다)")
    ap.add_argument("--ledger", required=True, help="계정별원장 엑셀")
    ap.add_argument("--sheet", help="원장 시트 이름")
    ap.add_argument("--work", required=True, help="cf_run.py 가 만든 cf_work.json")
    ap.add_argument("--min", type=float, default=0.0,
                    help="이 금액 미만은 알리지 않는다 (기본 0). 수행중요성을 넣으면 좋다")
    a = ap.parse_args()

    for p in (a.ledger, a.work):
        if not os.path.exists(p):
            raise SystemExit("파일이 없다: %s" % p)
    with io.open(a.work, encoding="utf-8") as f:
        work = json.load(f)
    led = read_ledger(a.ledger, a.sheet)
    lmap = {}
    for nm, e in led.items():
        lmap.setdefault(norm(nm), {"dr": 0.0, "cr": 0.0, "names": []})
        lmap[norm(nm)]["dr"] += e["dr"]
        lmap[norm(nm)]["cr"] += e["cr"]
        lmap[norm(nm)]["names"].append(nm)

    # 계정마다 이미 비현금(NC)으로 뺀 금액을 센다. 이미 갈라 놓은 것은 조용히 넘긴다
    nc = {}
    for x in work.get("allocations", []):
        if str(x.get("group", "")).startswith("NC"):
            k = norm(x.get("account"))
            nc[k] = nc.get(k, 0.0) + abs(float(x.get("amount") or 0))

    hits = []
    for acc in work.get("accounts", []):
        nm = acc.get("account")
        k = norm(nm)
        e = lmap.get(k)
        if not e:
            continue
        net = float(acc.get("cur") or 0) - float(acc.get("pri") or 0)
        hidden = min(e["dr"], e["cr"])        # 서로 지워진 부분
        if hidden < a.min or hidden <= abs(net):
            continue
        hits.append((hidden, nm, net, e["dr"], e["cr"], nc.get(k, 0.0)))
    hits.sort(reverse=True)

    W("순액 뒤에 숨은 총액  (원장 %d계정 / 정산표 %d계정)\n"
      % (len(lmap), len(work.get("accounts", []))))
    W("=" * 104 + "\n")
    if not hits:
        W("  걸린 계정이 없다\n")
        return 0
    W("  %-26s %16s %16s %16s %16s\n"
      % ("계정과목", "잔액 증감", "원장 총차변", "원장 총대변", "숨은 총액"))
    f = lambda x: "{:,.0f}".format(x)
    for hidden, nm, net, dr, cr, ncamt in hits:
        mark = "" if ncamt else "   <-- 비현금 배분 없음"
        W("  %-26s %16s %16s %16s %16s%s\n"
          % (nm[:26], f(net), f(dr), f(cr), f(hidden), mark))
    W("\n  '숨은 총액' 은 들어오고 나간 것이 서로 지워진 금액이다.\n"
      "  순액으로 적어도 되는지(제1007호 22~24), 총액으로 갈라야 하는지,\n"
      "  그 안에 비현금 대체가 있는지를 원장에서 확인한다.\n"
      "  운전자본 계정은 순액이 정상이다. 이 도구는 막지 않고 자리만 짚는다.\n")
    offbook(lmap, work, a.min)
    return 0


def offbook(lmap, work, floor):
    """원장에서는 움직였는데 **정산표에 계정이 없는** 것을 찾는다.

    잔액 증감 방식의 사각지대다. 당기 중에 사고 당기 중에 팔면 기말 잔액이
    0 이라 정산표에 줄이 서지 않는다. 그러면 계정별 항등식에도, 3활동 대사
    에도, 손익 대사에도 걸리지 않는다 — 애초에 계정이 없기 때문이다.

    예: 리스차량을 인수해 같은 해에 매각하면 원장 차변·대변이 같은 금액
    (예: 30,000,000)으로 순액 0 이라 정산표에 차량운반구 줄이 없다. 비현금으로
    두기 쉬운데, 맞는 표시는 '차량운반구의 취득 (30,000,000)' 을 투자활동
    유출로 세우는 것이다. 취득과 처분이 각각 현금이기 때문이다.

    재고·매입채무처럼 회전만 큰 계정도 함께 걸린다. 판단은 사람이 한다.
    """
    have = set()
    for acc in work.get("accounts", []):
        have.add(norm(acc.get("account")))
    # 손익 계정은 정산표의 **재무상태표** 목록에 없는 것이 당연하다. 걸러내지
    # 않으면 비용·수익이 수십 줄 쏟아져 정작 볼 것이 묻힌다. 수십 줄 중
    # 진짜는 한두 줄이다. 이름으로 거르므로 완벽하지 않다 — 놓치는 쪽보다
    # 시끄러운 쪽이 나으니 애매하면 남긴다.
    PL = ("매출", "매입", "원가", "비용", "손실", "이익", "수익", "급여", "상각",
          "수수료", "임차료", "보험료", "운반비", "접대비", "광고", "연구개발",
          "전시회", "여비", "교통", "복리후생", "세금과공과", "소모품", "도서인쇄",
          "차량유지", "건물관리", "리스료", "잡급", "퇴직", "주식보상", "외환",
          "외화", "이자", "전력", "통신", "수도", "교육", "회의", "잡비", "장려")
    for x in (work.get("pl") or []):
        for acc in (x.get("accounts") or []):
            have.add(norm(re.sub(r"\(.*", "", str(acc))))
    hits = []
    for k, e in lmap.items():
        if k in have:
            continue
        if any(k in h or h in k for h in have if len(h) > 3):
            continue                      # 이름이 조금 달라도 같은 계정이면 넘긴다
        nm0 = e["names"][0]
        if any(p in nm0 for p in PL):
            continue                      # 손익 계정
        turn = min(e["dr"], e["cr"])
        if max(e["dr"], e["cr"]) < max(floor, 1.0):
            continue
        hits.append((turn, nm0, e["dr"], e["cr"]))
    hits.sort(reverse=True)
    W("\n정산표에 계정이 없는데 원장에서 움직인 것\n")
    W("=" * 104 + "\n")
    if not hits:
        W("  없다\n")
        return
    f = lambda x: "{:,.0f}".format(x)
    W("  %-26s %16s %16s %16s\n" % ("계정과목", "원장 총차변", "원장 총대변", "순증감"))
    for turn, nm, dr, cr in hits:
        mark = "   <-- 잔액 0. 당기 중 취득·처분이 끝났는지 본다" if turn > 0 and abs(dr - cr) < 1 else ""
        W("  %-26s %16s %16s %16s%s\n" % (nm[:26], f(dr), f(cr), f(dr - cr), mark))
    W("\n  기말 잔액이 0 이면 정산표에 줄이 서지 않는다. 그러나 당기 중에 사고 판\n"
      "  것이라면 **취득도 처분도 각각 현금**이었을 수 있다. 그때는 투자활동에\n"
      "  총액으로 세워야 한다. 재고 내부 대체처럼 회전만 큰 것은 넘어가도 된다.\n")


if __name__ == "__main__":
    sys.exit(main())
