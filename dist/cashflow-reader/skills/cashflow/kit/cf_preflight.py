# -*- coding: utf-8 -*-
"""배분 입력을 엔진 **앞에서** 거부한다.

왜 필요한가
    배분을 손으로 쓰면 사무 오류가 난다. 계정명 오타, basis 빈 칸, 부호 반전,
    비현금 짝 불일치, 회계정책과 어긋난 그룹. 이것들은 엔진을 돌려야 드러났고,
    그마저도 조용히 버려지거나(빈 basis) 다른 증상으로 나타났다(부호 반전은
    미설명 잔액이 두 배로).

    손으로 쓴 배분에서 나는 오류는 대부분 이 여섯 유형이다. 엔진을 몇 번씩
    다시 돌리게 만드는데, 전부 입력을 받은 순간 잡을 수 있는 것들이다.

무엇을 보는가 (엔진을 돌리기 전에)

    [거부]  계정명이 정산표에 없다        비슷한 이름을 제시한다
    [거부]  basis 가 비어 있다            엔진이 그 배분을 버린다
    [거부]  group 이 목록에 없다
    [거부]  현금 계정에 배분했다           현금 계정은 배분 대상이 아니다
    [거부]  비현금 차·대 합이 0 이 아니다   태그별로 짝 없는 것을 짚는다
    [거부]  회계정책과 그룹이 어긋난다      이자지급=재무인데 DIR 등
    [경고]  배분 뒤 잔액이 배분 전보다 커졌다  부호가 반대일 가능성
    [경고]  같은 계정·그룹·태그·금액이 둘     실수로 두 번 넣었을 가능성

거부가 하나라도 있으면 엔진을 돌리지 않는다. 경고는 알리고 계속한다.

실행

    python cf_preflight.py --map cf_map.json --alloc cf_alloc.json [--alloc ...]

cf_run.py 가 엔진 직전에 자동으로 부른다.

종료코드  0 통과 / 1 거부 있음 / 2 입력 오류
"""
from __future__ import unicode_literals

import argparse
import difflib
import io
import json
import os
import re
import sys
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
for p in (HERE, os.path.join(HERE, "engine")):
    if p not in sys.path:
        sys.path.insert(0, p)

GROUPS = ("NI", "DIR", "REV", "EXP", "WC", "INV_OUT", "INV_IN",
          "FIN_OUT", "FIN_IN", "FX", "MERGE", "ADJ", "NC_DR", "NC_CR")
EPS = 0.5


def _u():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def norm(s):
    try:
        from cf_common import norm_account
        return norm_account(s)
    except Exception:
        return re.sub(r"[\s()\-_/]", "", str(s or "")).lower()


def fmt(v):
    return "{:,.0f}".format(float(v))


def E_of(a):
    """차변측 증감. 자산은 당기-전기, 부채·자본은 전기-당기."""
    cur, pri = float(a.get("cur") or 0), float(a.get("pri") or 0)
    return (cur - pri) if a.get("side") == "asset" else (pri - cur)


def check(accounts, allocs, inputs=None):
    """(거부 목록, 경고 목록) 을 돌려준다. 문자열 리스트다."""
    bad, warn = [], []
    by_norm = {}
    for a in accounts:
        by_norm.setdefault(norm(a.get("account")), a)
    names = list(by_norm.keys())

    # ── 한 건씩
    seen = set()
    per_acc = defaultdict(float)
    for i, x in enumerate(allocs, 1):
        acct = str(x.get("account") or "")
        grp = str(x.get("group") or "")
        tag = str(x.get("tag") or "")
        amt = x.get("amount")
        where = "#%d %s / %s / %s" % (i, acct or "(계정 없음)", grp or "(그룹 없음)", tag)

        k = norm(acct)
        if not acct:
            bad.append("%s : account 가 없다" % where)
        elif k not in by_norm:
            near = difflib.get_close_matches(k, names, n=3, cutoff=0.55)
            hint = ", ".join(by_norm[n]["account"] for n in near) if near else "(비슷한 이름 없음)"
            bad.append("%s : 정산표에 없는 계정이다. 비슷한 것: %s" % (where, hint))
        elif by_norm[k].get("is_cash"):
            bad.append("%s : 현금 계정에는 배분하지 않는다. 현금 증감은 결과이지 배분이 아니다" % where)

        if grp not in GROUPS:
            bad.append("%s : group '%s' 은 목록에 없다 (%s)" % (where, grp, "/".join(GROUPS)))
        if not str(x.get("basis") or "").strip():
            bad.append("%s : basis 가 비어 있다. 엔진이 이 배분을 조용히 버린다" % where)
        if grp != "NI" and not tag:
            bad.append("%s : tag 가 없다. 공시 줄 이름이다" % where)
        try:
            amt = float(amt)
        except (TypeError, ValueError):
            bad.append("%s : amount 가 숫자가 아니다: %r" % (where, amt))
            amt = 0.0

        dup = (k, grp, norm(tag), round(amt))
        if dup in seen:
            warn.append("%s : 같은 계정·그룹·태그·금액이 이미 있다. 두 번 넣었는가" % where)
        seen.add(dup)
        per_acc[k] += amt

    # ── 부호 방향. 부호를 통째로 뒤집으면 Σ배분이 E 와 **같은 방향으로 E 만큼**
    # 간다. 그것만 잡는다. 엔진이 뒤에 운전자본·당기순이익을 자동으로 채우므로
    # 명시 배분이 일부만 닫는 것은 정상이다 — 그것까지 잡으면 오탐이 난다.
    # 예: E=-100 인 계정에 -100 을 넣으면 잔액이 -200 이 된다.
    for k, s in per_acc.items():
        a = by_norm.get(k)
        if not a or a.get("is_cash") or abs(E_of(a)) <= EPS:
            continue
        E = E_of(a)
        same_dir = (E > 0) == (s > 0) and abs(s) > EPS
        if same_dir and abs(s) >= abs(E) - EPS:
            warn.append("%s : Σ배분 %s 이 E %s 와 같은 방향으로 E 이상 움직인다. "
                        "부호를 뒤집은 것 같다 (닫히려면 Σ배분 = %s)"
                        % (a["account"], fmt(s), fmt(E), fmt(-E)))

    # ── 비현금 차·대: 태그별로 짝이 맞아야 한다
    nc = defaultdict(float)
    for x in allocs:
        if str(x.get("group") or "").startswith("NC"):
            try:
                nc[str(x.get("tag") or "")] += float(x.get("amount") or 0)
            except (TypeError, ValueError):
                pass
    tot = sum(nc.values())
    if abs(tot) > EPS:
        odd = [(t, v) for t, v in nc.items() if abs(v) > EPS]
        odd.sort(key=lambda tv: -abs(tv[1]))
        bad.append("비현금 차·대 합이 %s 다. 0 이어야 한다. 짝 없는 태그: %s"
                   % (fmt(tot), "; ".join("%s %s" % (t, fmt(v)) for t, v in odd[:6])))
        bad.append("   -> 짝이 손익 계정이면 NC 가 아니다. EXP/REV/WC 로 보낸다. "
                   "짝이 재무상태표 계정이면 그 계정에 같은 태그로 반대 부호를 넣는다")

    # ── 사전의 주 그룹과 배분 그룹. 차입금 상환을 운전자본으로, 유형자산 취득을 재무활동으로
    # 적어도 계정 항등식은 닫히고 분개장이 없으면 어디서도 안 잡힌다. 사전(account_map)이 그 계정을
    # 재무·투자 계정으로 알고 있을 때만 본다. 사전에 없는 계정(추정 분류)은 근거가 약해 보지 않는다.
    # 정상인 예외(설비 미지급금 지급 등)는 사유가 있어야 한다:
    #   inputs.활동혼합계정 에 그 계정의 성격을 적었거나(해당없음 아님), inputs.분류사유 {계정: 사유}
    ACT = {"WC": "영업", "INV_OUT": "투자", "INV_IN": "투자", "FIN_OUT": "재무", "FIN_IN": "재무"}
    mixed_ok = {norm(m.get("account") or "") for m in ((inputs or {}).get("활동혼합계정") or [])
                if not m.get("해당없음") and str(m.get("성격") or "").strip()}
    why = {norm(k): str(v or "").strip() for k, v in (((inputs or {}).get("분류사유")) or {}).items()}
    for i, x in enumerate(allocs, 1):
        k = norm(str(x.get("account") or ""))
        a = by_norm.get(k)
        rule = (a or {}).get("rule") or {}
        want = ACT.get(str(x.get("group") or ""))
        if not a or not want or not rule or rule.get("fallback") or rule.get("type") != "bs":
            continue
        # 사전 규칙은 이름 부분일치라 측을 가리지 않는다. 부채 「예수보증금」이 자산 규칙 「보증금」에
        # 걸리듯 규칙의 측과 계정의 측이 다르면 그 규칙은 이 계정의 근거가 아니다
        if rule.get("side") and a.get("side") and rule.get("side") != a.get("side"):
            continue
        home = [ACT.get((rule.get("primary") or {}).get("g"))]
        home += [ACT.get(z.get("g")) for z in (rule.get("also") or [])]
        home = [h for h in home if h]
        main = home[0] if home else None
        if main not in ("투자", "재무") or want in home:
            continue
        if k in mixed_ok or why.get(k):
            continue
        try:
            amt = fmt(float(x.get("amount") or 0))
        except (TypeError, ValueError):
            amt = str(x.get("amount"))
        bad.append("#%d %s / %s / %s %s : 사전은 이 계정을 %s활동 계정으로 보는데 %s활동(%s)에 배분했다. "
                   "분개장이 없으면 이 분류 오류는 산술로 안 잡힌다. 그룹을 고치거나, 맞는 분류면 "
                   "cf_alloc.json 의 inputs.분류사유 에 {\"%s\": \"사유\"} 를 적는다"
                   % (i, x.get("account"), x.get("group"), x.get("tag") or "", amt,
                      main, want, x.get("group"), x.get("account")))

    # ── 회계정책과 그룹
    pol = ((inputs or {}).get("회계정책") or {})
    def has(key, word):
        return word in str(pol.get(key) or "")
    # 기준이 제1118호여도 회계정책 문구(이자·배당의 활동)는 경고하지 않는다. 그 문구는
    # 종전 기준 표시(공시용(CF))의 정책이고, 공시용(CF)_1118 이 이자·배당을 투자·재무로
    # 옮긴다. 문구를 처음부터 투자·재무로 적고 INV_IN·FIN_OUT 으로 배분해도 된다
    gaap = str(pol.get("기준") or "").lower().replace("-", "")
    if gaap in ("kgaap", "gaap"):
        # 일반기업회계기준은 직접법 줄이 없다. DIR 은 공시표에서 갈 곳이 없어 영업이 어긋난다
        dirs = sorted(set(str(x.get("tag") or "") for x in allocs if str(x.get("group")) == "DIR"))
        if dirs:
            bad.append("기준이 일반기업회계기준(kgaap)인데 DIR 배분이 있다 (%s). 일반기업회계기준에는 "
                       "직접법 별도 표시가 없다. 이자·배당·법인세는 손익조정과 운전자본으로 흡수한다. "
                       "기준이 틀렸으면 --basis 를 고친다" % ", ".join(dirs[:4]))
    for x in allocs:
        if str(x.get("group")) != "DIR":
            continue
        t = norm(x.get("tag"))
        if "이자" in t and "지급" in t and has("이자의 지급", "재무"):
            bad.append("%s : 회계정책이 이자지급=재무활동인데 DIR 이다. DIR 은 영업으로 집계된다. "
                       "FIN_OUT 을 쓴다" % x.get("account"))
        if "이자" in t and ("수취" in t or "수입" in t) and has("이자의 수취", "투자"):
            bad.append("%s : 회계정책이 이자수취=투자활동인데 DIR 이다. INV_IN 을 쓴다"
                       % x.get("account"))
        if "배당" in t and ("수취" in t or "수입" in t) and has("배당금의 수취", "투자"):
            bad.append("%s : 회계정책이 배당수취=투자활동인데 DIR 이다. INV_IN 을 쓴다"
                       % x.get("account"))
    return bad, warn


# 거부·경고가 가리키는 문서. 메시지 본문으로 판별한다.
POINTERS = (
    ("정산표에 없는 계정",   "작업지시서 0-A §배분 한 건의 계약 (account)"),
    ("basis 가 비어",       "작업지시서 0-A §배분 한 건의 계약 (basis) / RULE-1"),
    ("tag 가 없다",         "작업지시서 0-A §배분 한 건의 계약 (tag)"),
    ("group '",             "작업지시서 4장 §그룹"),
    ("현금 계정에는",       "작업지시서 3장 §기본 항등식"),
    ("일반기업회계기준(kgaap)인데 DIR", "ch/01_기준과_정책.md §0-4 기준별 차이 한 장"),
    ("비현금 차·대 합",     "작업지시서 0-A §비현금(NC)의 계약"),
    ("회계정책이",          "작업지시서 0-A §그룹 선택 — 회계정책이 정한다"),
    ("사전은 이 계정을",    "ch/02_계정분류.md §0-2 네 개의 질문"),
    ("부호를 뒤집은",       "작업지시서 3장 §부호 입력 규칙"),
)


def point(msg):
    for key, where in POINTERS:
        if key in msg:
            return "%s\n         -> %s" % (msg, where)
    return msg


def report(bad, warn, n_alloc, w=None):
    w = w or sys.stdout.write
    w("입력 점검  배분 %d건\n" % n_alloc)
    if warn:
        w("  경고 %d건\n" % len(warn))
        for m in warn:
            w("    %s\n" % point(m))
    if bad:
        w("  거부 %d건 — 엔진을 돌리지 않는다\n" % len(bad))
        for m in bad:
            w("    %s\n" % point(m))
    if not bad and not warn:
        w("  이상 없음\n")
    return not bad


def main():
    _u()
    ap = argparse.ArgumentParser(description="배분 입력 점검 (엔진 앞)")
    ap.add_argument("--map", required=True)
    ap.add_argument("--alloc", action="append", default=[])
    a = ap.parse_args()
    from openpyxl import load_workbook
    from cf_common import load_json, load_account_map
    from build_cf import Builder
    cmap = load_json(a.map)
    src = cmap.get("source_file")
    if not src or not os.path.exists(src):
        sys.stdout.write("정산표를 못 찾았다: %s\n" % src)
        return 2
    b = Builder(load_workbook(src), load_workbook(src, data_only=True),
                cmap, load_account_map())
    b.read_wtb()
    allocs, inputs = [], None
    for p in a.alloc:
        d = load_json(p)
        allocs += (d.get("allocations") or [])
        if d.get("inputs"):
            inputs = d["inputs"]
    bad, warn = check(b.accounts, allocs, inputs)
    return 0 if report(bad, warn, len(allocs)) else 1


if __name__ == "__main__":
    sys.exit(main())
