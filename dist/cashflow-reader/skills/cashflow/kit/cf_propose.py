# -*- coding: utf-8 -*-
"""정산표만 보고 정할 수 있는 배분을 **제안**한다. 판단이 필요한 것은 건드리지 않는다.

왜 필요한가
    배분을 손으로 쓰면 그중 상당수는 판단이 필요 없는 것이다 — 유동성 대체 짝,
    감가상각누계액 증감, 증자. 이것을 손으로 쓰는 동안 오타·부호·빈 basis 가
    난다. 정산표에서 결정적으로 나오는 것은 도구가 초안을 만들고, 사람은
    **판단이 갈리는 것만** 쓴다.

무엇을 제안하는가 (정산표 잔액만으로 확실한 것)

    유동성 대체     이름이 유동/비유동 표지만 다른 두 계정이 정확히 반대로 움직임
                    -> 양쪽에 같은 태그로 NC 짝
    감가상각        감가상각누계액 계정의 증감 전액 -> EXP 감가상각비
                    (처분이 있으면 사람이 나눈다. 제안은 "처분 없음" 가정)
    증자            자본금과 주식발행초과금이 같은 해에 함께 늘어남 -> FIN_IN 유상증자
                    (발행비용이 있으면 총액으로 사람이 나눈다)

무엇을 제안하지 않는가
    대손충당금      제각·재분류·환입이 섞이는 계정이라 잔액만으로 못 정한다
    차입금·보증금   총액 표시가 원칙이다. 순증감을 제안하면 순액으로 굳는다
    운전자본        엔진이 이미 자동으로 채운다
    유형·무형자산   취득·처분·대체가 섞인다. 원장을 봐야 한다

제안은 **별도 파일**로 나간다. 사람이 읽고 틀린 것을 지운 뒤 cf_alloc 에 합친다.
basis 에 [제안] 표식이 붙으므로 나중에 어느 것이 도구 초안이었는지 남는다.

실행

    python cf_propose.py --map cf_map.json --out 제안.json
    python cf_propose.py --map cf_map.json --alloc cf_alloc.json --out 제안.json
        (이미 명시 배분이 있는 계정은 건너뛴다)

종료코드  0 항상 (제안 전용)
"""
from __future__ import unicode_literals

import argparse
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

EPS = 0.5
# 증가·감소 원인이 다른 계정의 이름 조각. 순증감을 그대로 쓰면 틀린다 (ch/02 §0-3).
PARTIAL = ("미지급금", "미수금", "선급금", "선수금", "주식선택권", "상각누계액",
           "할인발행차금", "할증발행차금", "현재가치할인차금", "전환권조정")
# 키트가 다루지 않거나 얕게 다루는 주제. 계정명에서 보이면 해당 절과 기준서를 **먼저** 읽는다.
# 회사 이름이 아니라 주제어다. 목록은 ch/01 의 범위 지도와 같다.
UNTESTED = (
    (r"미청구공사|초과청구공사|공사손익|공사미수금|진행청구",
     "건설업 진행기준", "문서에 절이 없다. references/standards_basis.md 에도 없다. "
     "기준서 원문(제1115호)을 먼저 읽고 회계사에게 알린다"),
    (r"전환사채|신주인수권부사채|전환권조정|신주인수권조정|상환할증금",
     "전환사채·신주인수권", "ch/04_실무처리.md (다루지 않음)"),
    (r"확정급여|사외적립|퇴직급여충당",
     "확정급여제도", "ch/03 §확정급여채무·사외적립자산, ch/05 §(2) 재측정요소 — 수치는 자동 산출하지 않는다"),
    (r"사채할인발행|사채할증발행",
     "사채 발행차금", "ch/03 §차입금·사채, §이자를 계산할 때 반드시 먼저 그리는 분개 (다루지 않음)"),
    (r"정부보조금|국고보조|이연수익",
     "정부보조금", "ch/01, ch/04 (다루지 않음). 자산 취득 총액은 투자, 보조금 수령은 별도 표시"),
    (r"리스채권|금융리스채권|리스순투자",
     "리스 제공자", "문서에 절이 없다 (다루지 않음). 제1116호 제공자 회계를 읽고 회계사에게 알린다"),
    (r"주식선택권|주식보상|주가차액보상",
     "주식기준보상", "ch/02 §0-3 — 주식결제형은 증가분만, 현금결제형은 순증감"),
    (r"영업권|합병|사업결합",
     "사업결합", "ch/07 §사업결합으로 종속기업을 취득한 경우 — 취득분을 운전자본에서 뺀다 (MERGE)"),
    (r"해외사업환산|환산차이",
     "해외사업장 환산(FCTR)", "ch/07 §해외사업장 환산차이 (일부만 다룸)"),
    (r"파생상품|통화선도|스왑|옵션",
     "파생상품", "ch/03 §파생상품의 활동 분류"),
    (r"건설중인|개발비|적격자산",
     "자본화 차입원가", "ch/03 §자본화 차입원가 (1007.32) — 이자지급 총액에 포함, 취득 유출에서 제외"),
)
CUR_MARK = re.compile(r"\(유동\)|\(비유동\)|유동성|비유동성|비유동|유동|장기|단기")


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
    cur, pri = float(a.get("cur") or 0), float(a.get("pri") or 0)
    return (cur - pri) if a.get("side") == "asset" else (pri - cur)


def stem(name):
    """유동/비유동/장단기 표지를 벗긴 이름. 짝을 찾는 열쇠다."""
    return norm(CUR_MARK.sub("", str(name or "")))


def propose(accounts, covered):
    """제안 목록. covered 는 이미 명시 배분이 있는 계정의 norm 이름 집합."""
    out, notes = [], []
    live = [a for a in accounts if not a.get("is_cash") and abs(E_of(a)) > EPS]

    def add(a, group, tag, amount, why):
        out.append({"account": a["account"], "group": group, "tag": tag,
                    "amount": int(round(amount)), "source": "cf_propose (정산표 잔액)",
                    "basis": "[제안] " + why})

    # ── 유동성 대체 짝
    by_stem = defaultdict(list)
    for a in live:
        by_stem[stem(a["account"])].append(a)
    for key, grp in by_stem.items():
        if len(grp) < 2:
            continue
        for i in range(len(grp)):
            for j in range(i + 1, len(grp)):
                x, y = grp[i], grp[j]
                if x["side"] != y["side"]:
                    continue
                Ex, Ey = E_of(x), E_of(y)
                if abs(Ex + Ey) <= EPS:
                    if norm(x["account"]) in covered or norm(y["account"]) in covered:
                        continue
                    tag = "유동성 대체"
                    add(x, "NC_CR" if -Ex > 0 else "NC_DR", tag, -Ex,
                        "%s 와 정확히 반대로 움직였다 (%s / %s). 결산 재분류로 본다"
                        % (y["account"], fmt(Ex), fmt(Ey)))
                    add(y, "NC_CR" if -Ey > 0 else "NC_DR", tag, -Ey,
                        "%s 와 짝" % x["account"])
                else:
                    notes.append("유동성 짝 후보인데 금액이 안 맞는다: %s %s / %s %s "
                                 "— 한쪽에 현금 거래가 섞였다. 원장을 본다"
                                 % (x["account"], fmt(Ex), y["account"], fmt(Ey)))

    # ── 감가상각누계액
    for a in live:
        n = a["account"]
        if norm(n) in covered or a["side"] != "asset":
            continue
        if ("상각누계액" in n or "감가상각누계" in n) and "손상" not in n:
            E = E_of(a)
            if E < 0:                       # 누계액이 커졌다 (차감계정이 더 음수)
                tag = "무형자산상각비" if any(k in n for k in ("무형", "소프트웨어", "특허", "상표", "개발비")) \
                      else "감가상각비"
                add(a, "EXP", tag, -E,
                    "누계액 증가 전액을 상각으로 본다. 처분·제각이 있으면 나눈다")
            else:
                notes.append("%s 누계액이 줄었다 (%s). 처분·제각이다. 원장을 본다" % (n, fmt(E)))

    # ── 증자
    cap = [a for a in live if a["side"] == "equity" and "자본금" in a["account"]
           and "감자" not in a["account"]]
    apic = [a for a in live if a["side"] == "equity" and "주식발행초과금" in a["account"]]
    if cap and apic and all(E_of(a) < 0 for a in cap + apic):
        for a in cap + apic:
            if norm(a["account"]) in covered:
                continue
            add(a, "FIN_IN", "유상증자", -E_of(a),
                "자본금과 주식발행초과금이 같이 늘었다. 발행비용이 있으면 총액으로 나눈다")
    elif cap and any(E_of(a) < 0 for a in cap):
        notes.append("자본금이 늘었는데 주식발행초과금이 같이 안 움직였다. 무상증자·전환 등이다. 원장을 본다")

    # ── 경고 (제안하지 않는다). 부분관련 계정과 다루지 않는 주제
    for a in live:
        n = a["account"]
        if norm(n) in covered:
            continue
        if any(k in n for k in PARTIAL):
            notes.append("[부분관련] %s E=%s — 증가·감소 원인이 다르다. 순증감을 쓰지 "
                         "않는다. 갈라 적는다 -> ch/02_계정분류.md §0-3" % (n, fmt(E_of(a))))
    seen = set()
    for a in accounts:
        for pat, topic, where in UNTESTED:
            if topic in seen or not re.search(pat, a["account"]):
                continue
            seen.add(topic)
            notes.append("[범위] %s 계정이 있다 (%s). 키트가 다루지 않거나 얕게 다루는 주제다. "
                         "먼저 읽는다 -> %s" % (topic, a["account"], where))
    return out, notes


def main():
    _u()
    ap = argparse.ArgumentParser(description="정산표 잔액으로 확실한 배분을 제안한다")
    ap.add_argument("--map", required=True)
    ap.add_argument("--alloc", action="append", default=[],
                    help="이미 있는 명시 배분. 그 계정은 건너뛴다")
    ap.add_argument("--out", default="cf_제안.json")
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
    covered = set()
    for p in a.alloc:
        for x in (load_json(p).get("allocations") or []):
            covered.add(norm(x.get("account")))

    out, notes = propose(b.accounts, covered)
    W = sys.stdout.write
    W("배분 제안  정산표 %d계정 / 명시 배분 있는 계정 %d개 제외\n" % (len(b.accounts), len(covered)))
    W("=" * 96 + "\n")
    if out:
        W("  %-30s %-8s %-16s %18s\n" % ("계정", "그룹", "태그", "금액"))
        for x in out:
            W("  %-30s %-8s %-16s %18s\n" % (x["account"][:30], x["group"], x["tag"][:16], fmt(x["amount"])))
    else:
        W("  제안할 것이 없다\n")
    if notes:
        W("\n  확인 대상 (제안하지 않았다). [범위] 는 다루지 않는 주제, [부분관련] 은 순증감 금지 계정\n")
        for n in notes:
            W("    - %s\n" % n)
    if out:
        with io.open(a.out, "w", encoding="utf-8") as f:
            json.dump({"_주석": "cf_propose 가 정산표 잔액만으로 만든 초안. 읽고 틀린 것을 지운 뒤 "
                                "cf_alloc 에 합친다. basis 의 [제안] 표식은 남겨 둔다",
                       "allocations": out}, f, ensure_ascii=False, indent=1)
        W("\n  저장: %s  (%d건)\n" % (a.out, len(out)))
    W("  이것은 초안이다. 처분·제각·발행비용이 있으면 사람이 나눈다\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
