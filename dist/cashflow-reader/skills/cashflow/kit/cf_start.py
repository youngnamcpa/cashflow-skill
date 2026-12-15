# -*- coding: utf-8 -*-
"""시작하기 전에 — 무엇을 받아야 하는지 먼저 안내한다.

왜 먼저 하는가
    자료가 빈 채로 시작하면 그 자리를 추정으로 메우게 된다. 추정한 숫자는 나중에
    되짚기 어렵고, 산술 검증은 그것도 통과시킨다. 그래서 **일을 시작하기 전에**
    무엇이 필요한지 알려주고, 없는 것은 없는 채로 두기로 합의하고 들어간다.

두 가지 방식
    python cf_start.py                    자료 없이 — 표준 요청 목록
    python cf_start.py --map cf_map.json  정산표를 읽고 — 그 회사에 맞는 목록

    두 번째가 훨씬 낫다. 정산표에 어떤 계정이 있는지 보고, 그 계정 때문에 필요한
    명세서만 골라 준다. 없는 계정의 자료를 달라고 하지 않는다.

    --pbc 요청서.md 를 주면 회사에 그대로 보낼 수 있는 문서로 저장한다.

계정 이름으로 판단하는 부분이 있는데, 이것은 **분류가 아니라 질문 생성**이다.
답은 사람이 자료를 보고 넣는다.
"""
from __future__ import unicode_literals

import argparse
import io
import json
import os
import sys
from collections import OrderedDict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "engine"))
sys.path.insert(0, HERE)

enc = (getattr(sys.stdout, "encoding", "") or "").lower().replace("-", "")
if enc != "utf8":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


MUST = [
    ("정산표 (WTB)",
     "계정과목 / 당기말 / 전기말. 손익계산서·제조원가명세서 시트가 같이 있어야 한다",
     "이것이 없으면 시작할 수 없다"),
    ("전기 공시 현금흐름표",
     "전기 감사보고서의 현금흐름표와 현금흐름 관련 주석",
     "회계정책(이자·배당을 어느 활동에 두는가), 표시항목 이름, 순액 표시 여부가 "
     "여기에만 있다. 장부를 아무리 봐도 안 나온다. 전자공시 대상이면 "
     "dart_cf.py 로 자동으로 받는다"),
    ("총계정원장 또는 분개장",
     "계정별 차·대변과 상대계정. 엑셀(xlsx)",
     "잔액만으로는 한 계정 안에 섞인 거래를 못 가른다. 분개장이 있으면 현금 원장 "
     "대사(cf_cash_ledger.py)까지 돌아 분류 오류를 한 겹 더 잡는다"),
]

POLICY_ASK = [
    "이자의 수취·지급을 영업·투자·재무 중 어디에 두는가",
    "배당금의 수취를 영업과 투자 중 어디에 두는가 (지급은 재무 고정)",
    "법인세 납부를 영업 외로 뺀 것이 있는가",
    "순액으로 표시하는 항목이 있는가 (회전이 빠른 단기금융상품 등)",
    "연결재무제표인가 별도재무제표인가",
    "당기 중 합병·사업결합·지배력 변동이 있었는가",
]

# 계정이 있으면 그 명세서가 필요하다. **분류용 사전이 아니라 질문 생성용이다.**
NEEDS = OrderedDict([
    ("유형자산 명세서 (취득·처분·상각·대체)",
     ("건물", "구축물", "기계장치", "차량운반구", "비품", "시설장치", "토지",
      "건설중인자산", "감가상각누계액")),
    ("무형자산 명세서",
     ("영업권", "산업재산권", "특허권", "상표권", "소프트웨어", "개발비",
      "회원권", "무형자산")),
    ("리스 스케줄 (이자·리스료·재측정)",
     ("사용권자산", "리스부채", "금융리스")),
    ("퇴직급여 계리평가보고서 / 충당부채 명세",
     ("퇴직급여충당부채", "확정급여채무", "사외적립자산", "퇴직연금")),
    ("차입금 명세서 (차입·상환·유동성대체·이자)",
     ("차입금", "사채", "전환사채", "신주인수권부사채", "할인발행차금")),
    ("지분법 평가내역 (지분법손익·배당·자본변동)",
     ("종속기업투자", "관계기업투자", "지분법")),
    ("금융자산 명세 (취득·처분·평가·재순환)",
     ("금융자산", "매도가능", "만기보유", "유가증권", "정기예금", "금융상품")),
    ("외화평가 명세 (계정별 환산손익)",
     ("외화", "외환")),
    ("대손충당금 증감내역 (전입·환입·제각)",
     ("대손충당금", "손실충당금")),
    ("재고자산 명세 (감모·평가·폐기·타계정대체)",
     ("제품", "상품", "재공품", "원재료", "부재료", "저장품", "평가충당금")),
    ("정부보조금 내역 (상환의무 유무)",
     ("정부보조금", "국고보조금")),
    ("자본거래 내역 (증자·배당·자기주식·전환)",
     ("자본금", "주식발행초과금", "자기주식", "이익잉여금")),
])

# 활동이 섞여 성격별 잔액을 받아야 하는 계정.
# 목록의 원본은 cf_verify.MIXED_HINT 하나다. 두 곳에 따로 적으면 반드시 어긋난다.
try:
    from cf_verify import MIXED_HINT as _MH
    MIXED = tuple(_MH)
except Exception:
    MIXED = ("미수금", "미지급금", "선급금", "선수금", "미지급비용", "미수수익")


def needs_for(name):
    """이 계정 때문에 필요한 명세서 이름."""
    for doc, keys in NEEDS.items():
        if any(k in name for k in keys):
            return doc
    return None


def stuck(work_path):
    """지금 어디서 막혔는지, 그것 때문에 무엇이 필요한지.

    자료를 미리 다 받아 놓고 시작하는 일은 드물다. 받은 것으로 최대한 밀고 가다가
    막히면 **그 지점을 근거로** 요청하는 것이 현실이다. 여기서는 막힌 자리를
    금액과 함께 짚어 준다. "이것도 주세요" 가 아니라 "이 계정 이 금액 때문에
    이 자료가 필요합니다" 가 되게 한다.

    막히기 전에 지시서 7-1 의 여섯 단계를 먼저 훑는다. 1차에 '자료 부족' 으로
    분류한 것은 대개 진짜 공백이 아니다.
    """
    with io.open(work_path, encoding="utf-8") as f:
        doc = json.load(f)
    out = []

    for x in (doc.get("unexplained") or []):
        amt = float(x.get("amount") or 0)
        if abs(amt) < 0.5:
            continue
        nm = x.get("account") or ""
        out.append(("근거 없이 남은 잔액", nm, amt,
                    needs_for(nm) or "그 계정의 총계정원장 또는 증감 명세"))

    for x in (doc.get("allocations") or []):
        g, nm = x.get("group"), x.get("account") or ""
        amt = float(x.get("amount") or 0)
        if abs(amt) < 0.5:
            continue
        if g == "ADJ":
            out.append(("기타 변동으로 미분해", nm, amt,
                        needs_for(nm) or "그 계정의 증감 명세"))
        elif x.get("source") == "잔여":
            # 운전자본 잔여는 정상이다. 손익에서 유도된 EXP·REV 도 태그가 붙어
            # 있으면 손익 대사가 따로 본다. 투자·재무·비현금에 잔여가 남은 것만
            # 진짜 막힌 것이다.
            risky = g in ("INV_OUT", "INV_IN", "FIN_OUT", "FIN_IN",
                          "NC_DR", "NC_CR", "MERGE")
            untagged = g in ("EXP", "REV") and not str(x.get("tag") or "").strip()
            if risky or untagged:
                out.append(("잔여로 밀어 넣음", nm, amt,
                            needs_for(nm) or "그 계정의 총계정원장"))

    inp = doc.get("inputs") or {}
    for u in (inp.get("미확인") or []):
        out.append(("작성자가 미확인으로 남김", "-", None, u))
    for m in (inp.get("활동혼합계정") or []):
        if str(m.get("미확인") or "").strip():
            out.append(("성격별 잔액 일부 미확인", m.get("account"), None,
                        "%s — %s" % ("계정별잔액명세서", m["미확인"])))
    if not inp:
        out.append(("선입력이 없음", "-", None,
                    "회계정책(전기 공시 CF)과 활동 혼합 계정의 성격별 잔액"
                    "(계정별잔액명세서)"))

    for x in (doc.get("cash_ledger_diff") or []):
        out.append(("현금 원장과 차이", x.get("account"), x.get("diff"),
                    "그 거래의 전표 사슬. 경유 계정인지 분류 오류인지"))

    if not doc.get("cash_ledger"):
        out.append(("현금 원장 대사를 못 함", "-", None,
                    "분개장(xlsx). 활동 사이에서만 옮긴 분류 오류는 이것 없이는 "
                    "산술로 안 잡힌다"))
    if not doc.get("pl"):
        out.append(("손익 대사를 못 함", "-", None,
                    "정산표의 손익계산서·제조원가명세서 시트. cf_run.py 로 돌리면 "
                    "자동으로 잡힌다"))
    dirs = [x for x in (doc.get("allocations") or []) if x.get("group") == "DIR"]
    if dirs and not doc.get("direct_checks"):
        out.append(("직접법 대사가 없음", "-", None,
                    "이자·배당·법인세의 계정별잔액명세서. 손익과 잔액에서 "
                    "산출액을 쌓아 대사해야 한다"))
    return out


def scan(cmap_path):
    from openpyxl import load_workbook
    from cf_common import load_json, load_account_map
    from build_cf import Builder
    cmap = load_json(cmap_path)
    src = cmap.get("source_file")
    if not src or not os.path.exists(src):
        raise SystemExit("정산표를 찾지 못했다: %s" % src)
    b = Builder(load_workbook(src), load_workbook(src, data_only=True),
                cmap, load_account_map())
    b.read_wtb()
    moved = [a for a in b.accounts
             if not a["is_cash"] and abs(a["cur"] - a["pri"]) > 0.5]
    return cmap, b.accounts, moved


def main():
    ap = argparse.ArgumentParser(description="현금흐름표 작성 전 자료 안내")
    ap.add_argument("--map", help="cf_map.json. 주면 그 회사에 맞게 골라 준다")
    ap.add_argument("--pbc", help="회사에 보낼 요청서를 이 경로에 저장한다")
    ap.add_argument("--work", help="cf_work.json. 지금 막힌 지점만 짚어 요청서를 만든다")
    a = ap.parse_args()

    L = []

    def w(s=""):
        L.append(s)

    # ── 작업 중 추가 요청. 받은 자료로 밀고 가다 막혔을 때 쓴다.
    if a.work:
        items = stuck(a.work)
        w("현금흐름표 작성 — 추가로 필요한 자료")
        w("=" * 62)
        w("")
        if not items:
            w("막힌 곳이 없다. 추가로 받을 자료가 없다.")
        else:
            w("받은 자료로 여기까지 왔고, 아래에서 막혔다. 항목마다 왜 필요한지")
            w("금액과 함께 적었다.")
            w("")
            for i, (why, acc, amt, need) in enumerate(items, 1):
                head = "%d) [%s]" % (i, why)
                if acc and acc != "-":
                    head += " %s" % acc
                if amt is not None:
                    head += "  %s" % "{:,.0f}".format(float(amt))
                w(head)
                w("     필요: %s" % need)
            w("")
            w("못 받으면 그 자리는 '미확인' 으로 남기고 간다. 추정하지 않는다.")
        text = "\n".join(L)
        sys.stdout.write(text + "\n")
        if a.pbc:
            with io.open(a.pbc, "w", encoding="utf-8") as f:
                f.write("# 현금흐름표 작성 추가 자료 요청\n\n```\n" + text + "\n```\n")
            sys.stdout.write("\n요청서: %s\n" % a.pbc)
        return 0

    w("현금흐름표 작성 — 시작하기 전에 받을 것")
    w("=" * 62)
    w("")
    w("자료가 빈 채로 시작하면 그 자리를 추정으로 메우게 된다. 추정한 숫자는")
    w("나중에 되짚기 어렵고 산술 검증은 그것도 통과시킨다. 그래서 먼저 맞춘다.")
    w("")
    w("[1] 없으면 시작할 수 없는 것")
    for i, (nm, what, why) in enumerate(MUST, 1):
        w("  %d) %s" % (i, nm))
        w("     - %s" % what)
        w("     - %s" % why)
    w("")

    accounts, moved = None, None
    if a.map:
        try:
            cmap, accounts, moved = scan(a.map)
            w("[2] 이 회사에 필요한 명세서  (정산표 계정 %d개 중 움직인 것 %d개)"
              % (len(accounts), len(moved)))
            names = [x["account"] for x in moved]
            hit_any = False
            for doc, keys in NEEDS.items():
                hits = sorted(set(n for n in names
                                  if any(k in n for k in keys)))
                if not hits:
                    continue
                hit_any = True
                w("  - %s" % doc)
                w("      해당 계정: %s" % ", ".join(hits[:8])
                  + (" 외 %d개" % (len(hits) - 8) if len(hits) > 8 else ""))
            if not hit_any:
                w("  해당 계정이 없다. 정산표 범위 설정을 확인한다")
            w("")
            mx = sorted(set(n for n in names if any(k in n for k in MIXED)))
            if mx:
                w("[3] 계정별잔액명세서가 꼭 필요한 계정  (활동이 섞인다)")
                for n in mx:
                    w("  - %s : 전기말·당기말 중 투자·재무 관련 금액이 얼마인가" % n)
                w("     한공회 심사·감리지적사례 KICPA-2022-25 · 26 이 이 계정들을")
                w("     '기존 분류관행대로 처리하면 오류 가능성이 높다' 고 지적했다")
                w("")
        except SystemExit as e:
            w("[2] 정산표를 읽지 못해 맞춤 목록을 못 만들었다: %s" % e)
            w("")
    else:
        w("[2] 계정별잔액명세서  (활동이 섞이는 계정)")
        w("  미수금·미지급금·선급금·선수금·미지급비용·미수수익")
        w("  전기말·당기말 각각 투자·재무 관련 금액이 얼마인지")
        w("")
        w("[3] 계정이 있으면 함께 받을 것")
        for doc in NEEDS:
            w("  - %s" % doc)
        w("")
        w("  ※ --map cf_map.json 을 주면 정산표를 읽고 해당하는 것만 골라 준다")
        w("")

    w("[4] 회사에 물어서 확인할 것  (자료에 안 나온다)")
    for q in POLICY_ASK:
        w("  - %s" % q)
    w("")
    w("[5] 없으면 없는 대로 간다")
    w("  못 받은 것은 추정하지 않는다. 그 자리를 '미확인' 으로 남기고 진행한다.")
    w("  cf_inputs_템플릿.json 의 '미확인' 에 적으면 검증기가 계속 띄워 준다.")
    w("  빈 칸이 틀린 숫자보다 낫다.")

    text = "\n".join(L)
    sys.stdout.write(text + "\n")
    if a.pbc:
        with io.open(a.pbc, "w", encoding="utf-8") as f:
            f.write("# 현금흐름표 작성 자료 요청\n\n```\n" + text + "\n```\n")
        sys.stdout.write("\n요청서: %s\n" % a.pbc)
    return 0


if __name__ == "__main__":
    sys.exit(main())
