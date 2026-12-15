# -*- coding: utf-8 -*-
"""현금흐름표 산술 검증기.

무엇을 하는가
    배분이 산술적으로 닫혀 있는지만 확인한다. 어느 계정의 증감이 무슨 거래인지는
    판단하지 않는다. 그 판단은 원장·명세서를 읽은 사람(또는 에이전트)이 한다.

왜 필요한가
    이 일의 실패 방식은 "틀린 게 틀려 보인다"가 아니라 "틀린 게 완성돼 보인다"이다.
    무형자산상각비가 '처분'으로 잡혀도 시트는 멀쩡해 보인다. 게다가 openpyxl 은
    수식을 계산하지 않으므로, 엑셀에 수식만 써넣으면 만든 사람이 자기 산출물의
    결과를 볼 수 없다. 그래서 엑셀을 만들기 전에 숫자로 먼저 닫는다.

계정 이름이 이 파일에 한 줄도 없다. 회사가 바뀌어도 그대로 쓴다.

입력 (cf_work.json)
    {
      "meta": {"entity": "...", "cur_end": "2026-06-30", "pri_end": "2025-12-31"},
      "accounts": [
        {"account": "매출채권", "side": "asset",
         "cur": 12000000, "pri": 10000000, "is_cash": false}
      ],
      "allocations": [
        {"account": "매출채권", "group": "REV", "tag": "외화환산이익",
         "amount": -400000, "source": "원장", "basis": "..."}
      ]
    }

    side       asset | liability | equity
    is_cash    현금및현금성자산이면 true (기본 false)
    group      아래 GROUPS 참조
    basis      근거. 비어 있으면 경고한다. 근거 없는 숫자는 만들지 않는다.

선택 필드
    meta.net_income      손익계산서 당기순이익. 주면 NI 배분 합계와 대사한다
    consolidation        연결 모드. simple_sum·연결당기순이익·adjustments 를
                         주면 Σ연결조정=0, 조정별 가산=차감, 연결NI 대사를 검증한다
                         (지시서 7-2 장)
    cash_ledger          현금 원장에서 뽑은 상대계정별 실제 현금. 활동 사이에서만
                         옮긴 분류 오류를 본다. cf_cash_ledger.py 가 만든다
                         [{"account":"장기차입금","cash":1000000000}]
    journal_cf           분개장 직접법. 경유 계정까지 거래처 층으로 따라가 현금을
                         활동에 붙인 결과다. 있으면 cash_ledger 대신 이것과 맞춘다.
                         cf_journal.py 가 만들고 cf_run.py 가 채운다
                         {"totals":{"영업":..,"투자":..,"재무":..},"cash":{"change":..},
                          "gate":"fail","compare":{...},"draft":{...}}
    pl                   손익 모집단. 있으면 분류 오류(손익조정을 투자·재무로
                         옮기는 것)를 잡는다. cf_run.py 가 자동으로 채운다
                         [{"tag":"감가상각비","amount":1000000,"accounts":[...]}]
    inputs               **필수**. 원장에 없어 작성자가 넣어야 하는 것.
                         회계정책(전기 공시 CF)과 활동 혼합 계정의 성격별 잔액
                         (계정별잔액명세서). `cf_inputs_템플릿.json` 참조
    direct_checks        직접법 항목 대사. DIR 배분이 있으면 **필수**.
                         [{"tag":"이자의 지급","computed":-500000,
                           "basis":"...","build_up":[{"item":"이자비용","amount":...}]}]
    accounts[].fctr      그 계정에서 걸러낸 해외사업장환산차이 (연결 전용)
    accounts[].fctr_capital  자본의 해외사업환산차이 계정에 true. fctr 쓸 때 필수

실행
    python cf_verify.py cf_work.json
    종료코드 0 = 통과, 1 = 안 맞음, 2 = 입력 오류
"""
import io
import json
import os
import re
import sys
from collections import OrderedDict, defaultdict

def _utf8_stdout():
    """윈도우 콘솔에서 한글이 깨지지 않게 한다.

    모듈마다 TextIOWrapper 로 새로 감싸면 앞의 래퍼가 수거되면서 버퍼를 닫아
    'I/O operation on closed file' 이 난다. reconfigure 는 새 객체를 만들지 않는다.
    """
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

EPS = 0.5

# 표시 그룹. 부호는 전부 '현금흐름표에 그대로 더할 값' 이다.
#   비용 가산은 +, 수익 차감은 -, 유출은 -, 유입은 +
GROUPS = OrderedDict([
    ("NI",      ("영업", "당기순이익")),
    ("DIR",     ("영업", "직접법 (이자·배당·법인세)")),
    ("EXP",     ("영업", "유출없는 비용 가산")),
    ("REV",     ("영업", "유입없는 수익 차감")),
    ("WC",      ("영업", "영업활동 자산·부채 변동")),
    ("INV_OUT", ("투자", "투자활동 현금유출")),
    ("INV_IN",  ("투자", "투자활동 현금유입")),
    ("FIN_OUT", ("재무", "재무활동 현금유출")),
    ("FIN_IN",  ("재무", "재무활동 현금유입")),
    ("FX",      ("환율", "현금및현금성자산 환율변동효과")),
    ("NC_DR",   ("비현금", "비현금거래 차변")),
    ("NC_CR",   ("비현금", "비현금거래 대변")),
    ("MERGE",   ("비현금", "합병·사업결합 승계")),
    ("ADJ",     ("비현금", "기타 변동 (미분해)")),
])
CASH_ACTIVITIES = ("영업", "투자", "재무", "환율")


def norm(v):
    return "".join(str(v or "").split())


# 검증이 실패했을 때 열 문서. 메시지 앞머리로 판별해 끝에 붙인다.
# 표(작업지시서 「검증 실패 -> 갈 곳」)를 찾아가지 않아도 되게 출력이 직접 가리킨다.
# 도구가 원인을 정확히 알려 줘도 사람이 표를 찾아가지 않으면 같은 실수를 되풀이한다.
POINTERS = (
    (r"^계정별 배분이 닫히지 않았다",  "ch/05_막혔을때.md §7-1 여섯 단계 (자료 탓하기 전에)"),
    (r"^영업\+투자\+재무\+환율",       "① 비현금 차·대 합 ② FX 누락 순서 -> ch/06_검증과도구.md §검증 출력은 끝까지 읽는다"),
    (r"^비현금거래 차변·대변 합",     "작업지시서 0-A §비현금(NC)의 계약 / ch/03_계정유형별.md §비현금거래는 차·대변에 같은 태그를 쓴다"),
    (r"^손익 대사 \[.*\] 가 CF 조정에 없다", "ch/02_계정분류.md §손익이라고 다 조정하는 것이 아니다 — 처분손익의 판별 (1007.20)"),
    (r"^손익 대사 불일치",            "작업지시서 0-A §손익 태그의 계약 (pl_tag_alias) / ch/02_계정분류.md §조정하지 않는 손익은 사유를 적는다"),
    (r"^직접법",                      "ch/03_계정유형별.md §직접법 항목 · §5-3 항목별 현금 역산"),
    (r"^direct_checks",               "ch/03_계정유형별.md §직접법 항목"),
    (r"^활동 혼합 계정",              "ch/02_계정분류.md §0-3 순증감을 그대로 써도 되는 계정인가 / §0-2-1 선입력"),
    (r"^inputs",                      "작업지시서 0-A §그룹 선택 / ch/01_기준과_정책.md §전기 공시에서 확인하는 회계정책 선택 항목"),
    (r"^당기순이익이 두 번",          "작업지시서 4 §그룹 (NI 는 엔진이 넣는다)"),
    (r"^당기순이익",                  "ch/05_막혔을때.md §당기순이익이 소계행이다"),
    (r"^이익잉여금",                  "ch/05_막혔을때.md §(1) 자본(OCI) 세전·세후 페어링"),
    (r"^(FCTR|fctr)",                 "ch/07_연결.md §해외사업장 환산차이(FCTR)"),
    (r"^(연결조정|Σ연결조정|단순합산)", "ch/07_연결.md §총괄 항등식 — 조정의 합은 0 이다"),
    (r"^합병승계",                    "ch/07_연결.md §사업결합으로 종속기업을 취득한 경우 (승계 자산·부채는 운전자본에서 뺀다)"),
    (r"^기타 변동\(ADJ\)",            "ch/05_막혔을때.md §7-1 여섯 단계"),
    (r"^(당기말|전기말) 대차",        "ch/05_막혔을때.md §7 함정 (소계행·상위 열 계정명)"),
    (r"^\[.*\] 은 (자산|부채|자본) 인데", "ch/02_계정분류.md §0-2 네 개의 질문"),
    (r"^비현금거래 \[.*\] 의 .* 비현금으로 빠졌다", "ch/03_계정유형별.md §5-2 경유 계정 판정"),
    (r"^\[.*\] 투자·재무",            "ch/06_검증과도구.md §현금 원장 대사"),
    (r"^분개장",                      "ch/06_검증과도구.md §분개장 직접법 대사"),
    (r"^부분관련 계정",               "ch/02_계정분류.md §0-3 순증감을 그대로 써도 되는 계정인가"),
    (r"^적격자산 후보",               "ch/03_계정유형별.md §자본화 차입원가 (1007.32)"),
)


def point(msg):
    for pat, where in POINTERS:
        if re.search(pat, msg):
            return "%s\n      -> %s" % (msg, where)
    return msg


class Result(object):
    def __init__(self):
        self.errors = []          # 통과를 막는 것
        self.warnings = []        # 봐야 하는 것

    def fail(self, msg):
        self.errors.append(point(msg))

    def warn(self, msg):
        self.warnings.append(point(msg))

    @property
    def ok(self):
        return not self.errors


def load(path):
    with io.open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def debit_change(a):
    """차변측 증감 E. 자산은 당기-전기, 부채·자본은 전기-당기.

    이렇게 두면 계정 성격에 관계없이  E + Σ배분 = 0  하나로 검증된다.
    """
    return (a["cur"] - a["pri"]) if a["side"] == "asset" \
        else (a["pri"] - a["cur"])


def retained_earnings_check(accounts, per_acc, meta, res):
    """이익잉여금 대사. 당기순이익 + 자본 직접대체 = 이익잉여금 증감.

    당기순이익 말고 이익잉여금을 직접 건드리는 것이 있다. 기타포괄손익의 이익잉여금
    대체, 배당, 전기오류수정 같은 것이다. 이것들을 이름 붙여 놓지 않으면 계정별
    검증은 통과해도 왜 그만큼 움직였는지 아무도 모른다.

    편면분개(차변 없이 대변만 있는 수정분개)도 이 대사에서 드러난다.
    """
    re_acc = None
    for a in accounts:
        if any(x.get("group") == "NI" for x in per_acc[norm(a["account"])]):
            re_acc = a
            break
    if re_acc is None:
        res.warn("당기순이익(NI) 배분이 어느 계정에도 없다. 이익잉여금 대사를 못 한다")
        return None

    rows = per_acc[norm(re_acc["account"])]
    ni = sum(float(x["amount"]) for x in rows if x.get("group") == "NI")
    transfers = [x for x in rows if x.get("group") != "NI"]
    tr_sum = sum(float(x["amount"]) for x in transfers)
    delta = re_acc["cur"] - re_acc["pri"]

    declared = meta.get("net_income")
    if declared is not None and abs(float(declared) - ni) > EPS:
        nis = [x for x in rows if x.get("group") == "NI"]
        twice = (len(nis) >= 2 and abs(ni - 2 * float(declared)) <= EPS
                 and any(x.get("source") != "IS" for x in nis))
        if twice:
            res.fail("당기순이익이 두 번 들어갔다 (%s x 2). 엔진이 손익계산서 당기순이익을 "
                     "자동으로 넣으므로 배분 파일(cf_alloc.json)의 group NI 줄을 지운다"
                     % f"{float(declared):,.0f}")
        else:
            res.fail("당기순이익 배분(%s)이 meta.net_income(%s)과 %s 만큼 다르다"
                     % (f"{ni:,.0f}", f"{float(declared):,.0f}",
                        f"{ni - float(declared):,.0f}"))
    for x in transfers:
        if not str(x.get("basis") or "").strip():
            res.fail("이익잉여금 직접대체에 근거가 없다: %s %s"
                     % (x.get("tag") or x.get("group"),
                        f"{float(x['amount']):,.0f}"))
    return {"account": re_acc["account"], "ni": ni, "transfers": tr_sum,
            "delta": delta, "items": transfers}


def fctr_check(accounts, res):
    """해외사업장환산차이 자본 대사. 연결 전용이며 fctr 필드가 있을 때만 돈다.

    개별 자산·부채에서 걸러낸 FCTR 합계는 자본의 해외사업환산차이 변동액과 같아야
    한다. 안 맞으면 대개 거래일 환율을 써야 할 거래를 평균환율로 처리한 것이다.
    """
    tagged = [a for a in accounts if a.get("fctr") is not None]
    if not tagged:
        return None
    cap = [a for a in accounts if a.get("fctr_capital")]
    if len(cap) != 1:
        res.fail("fctr 필드를 쓰려면 자본의 해외사업환산차이 계정 하나에 "
                 "fctr_capital: true 를 줘야 한다 (현재 %d개)" % len(cap))
        return None
    asset = sum(float(a["fctr"]) for a in tagged if a["side"] == "asset")
    le = sum(float(a["fctr"]) for a in tagged if a["side"] != "asset")
    net = asset - le
    c = cap[0]
    delta = c["cur"] - c["pri"]
    if abs(net - delta) > EPS:
        res.fail("FCTR 자본 대사 불일치. 개별 자산·부채 환산효과 순액(%s) != "
                 "자본 해외사업환산차이 변동액(%s). 차이 %s. 거래일 환율을 써야 할 "
                 "거래를 평균환율로 처리했는지 본다"
                 % (f"{net:,.0f}", f"{delta:,.0f}", f"{net - delta:,.0f}"))
    return {"asset": asset, "le": le, "net": net, "capital": c["account"],
            "delta": delta}


# 활동이 섞이는 계정. **분류를 이 사전으로 하지 않는다.** 작성자에게 물을 질문을
# 띄우는 방아쇠일 뿐이고, 답은 사람이 계정별잔액명세서를 보고 넣는다.
# 근거: 한공회 심사·감리지적사례 KICPA-2022-25(투자유가증권 취득 미지급금을
# 영업으로 분류), KICPA-2022-26(유형자산 처분 미수금을 영업으로 분류).
# 두 사례 모두 시사점이 같다 — "영업·투자·재무 활동이 혼합된 계정과목(미수금,
# 미지급금, 선급금, 선수금 등)에 대해서는 기존의 분류관행에 따라 구분하는 것은
# 오류 발생 가능성이 높다".
MIXED_HINT = OrderedDict([
    ("미지급금", "자산 취득 관련 미지급 잔액. 일반기업회계기준 2.68 은 취득 "
              "직전·직후 지급액만 투자활동으로 보고, 2.71 은 자산 취득에 따른 "
              "부채의 지급을 재무활동에 넣는다"),
    ("미수금", "자산 처분 관련 미수 잔액. 처분 시점에 안 받았으면 그 해에는 "
             "현금이 없다(비현금거래·주석). 회수한 해가 투자활동 유입이다"),
    ("선급금", "자산 취득 계약금·중도금. 일반기업회계기준 10.46 은 유형자산 "
             "취득 지출을 건설중인자산에 넣도록 한다"),
    ("선수금", "자산 처분 선수금"),
    ("미지급비용", "이자 관련분과 무관분. K-IFRS 면 이자는 총액 조정, 나머지는 "
               "순액 운전자본"),
    ("미수수익", "이자·배당 관련분과 무관분"),
])


def pl_reconcile(allocs, doc, res):
    """손익계산서와 대사한다. **분류 오류를 잡는 유일한 산술 장치다.**

    계정별 항등식은 손익조정을 투자활동으로 옮겨도 그대로 닫힌다. 같은 계정 안에서
    그룹만 바뀌기 때문이다. 예: 무형자산상각비를 `EXP` 에서 `INV_IN` 으로 바꿔도
    계정 검증과 3활동 합계가 멀쩡히 통과한다.

    손익계산서는 배분과 다른 원천이다. 그 태그의 EXP·REV 합계가 손익 금액과 맞지
    않으면 어딘가로 빠져나간 것이다. 크기만 본다. 부호는 EXP/REV 구분이 이미 담고
    있고, 비용 계정의 환입은 부호가 뒤집혀 표시되기 때문이다.

    `doc["pl"]` 은 정산표에서 뽑아 태그까지 붙인 것이다. 이 파일에 계정 이름을 두지
    않으려고 태그를 밖에서 붙여 온다.
    """
    pl = doc.get("pl")
    if not pl:
        res.warn("pl 이 없어 손익 대사를 못 했다. 분류 오류(손익조정을 투자·재무로 "
                 "옮기는 것)는 계정별 항등식으로 안 잡힌다. cf_run.py 로 돌리면 "
                 "자동으로 채워진다")
        return None
    # 조정하지 않는 것이 맞는 손익. 태그 -> 사유
    excl = {}
    for k, v in ((doc.get("inputs") or {}).get("조정제외손익") or {}).items():
        if str(v or "").strip():
            excl[norm(k)] = str(v).strip()
    by_tag = defaultdict(float)
    for x in allocs:
        g = x.get("group")
        if g == "EXP":
            by_tag[norm(x.get("tag") or "")] += float(x["amount"])
        elif g == "REV":
            by_tag[norm(x.get("tag") or "")] -= float(x["amount"])
    rows = []
    used_alt = set()
    pl_tags = {norm(e.get("tag") or "") for e in pl}
    for e in pl:
        tag = norm(e.get("tag") or "")
        want = abs(float(e.get("amount") or 0))
        got = abs(by_tag.get(tag, 0.0))
        # 「감가상각비(제조원가 산입분)」처럼 손익 태그에 괄호를 붙여 공시를 나눈 배분은 같은 손익의
        # 일부다. 손익계산서·제조원가명세서를 합친 금액과 맞추려면 더해야 한다. 괄호 붙은 이름이
        # 그 자체로 손익 계정이면 따로 대사하므로 더하지 않는다
        subs = [k for k in by_tag if k.startswith(tag + "(") and k not in pl_tags
                and abs(by_tag[k]) > EPS] if tag else []
        if subs and abs(got - want) > EPS:
            tot = abs(by_tag.get(tag, 0.0) + sum(by_tag[k] for k in subs))
            if abs(tot - want) <= EPS:
                got = tot
                used_alt.update(subs)
        if abs(got - want) > EPS:
            # 키트 사전은 손익 계정을 대표 이름으로 접는다(대손상각비 -> 대손상각비(환입),
            # 리스이자비용 -> 이자비용). 배분 태그를 손익계산서 계정명 그대로 달았으면 같은 손익이다.
            # 이름이 달라 '누락' 으로 띄우면 진짜 누락과 구별이 안 되므로, 계정명 태그를 더해
            # 손익과 **정확히** 맞을 때만 받아들이고 알려 준다. 안 맞으면 원래대로 실패한다
            alts = [norm(re.sub(r"\([^()]*![0-9]+\)$", "", a))
                    for a in (e.get("accounts") or [])]
            alts = [a for a in dict.fromkeys(alts)
                    if a and a != tag and a not in used_alt and abs(by_tag.get(a, 0.0)) > EPS]
            if alts:
                tot = abs(by_tag.get(tag, 0.0) + sum(by_tag.get(k, 0.0) for k in subs if k in used_alt)
                          + sum(by_tag[a] for a in alts))
                if abs(tot - want) <= EPS:
                    got = tot
                    used_alt.update(alts)
                    res.warn("손익 대사 [%s] 는 배분 태그 [%s] 를 더해 맞췄다 (손익계산서 계정명). "
                             "공시 항목명을 하나로 정하려면 cf_map.json 의 pl_tag_alias 에 적는다"
                             % (e.get("tag"), ", ".join(alts)))
        d = got - want
        rows.append({"tag": e.get("tag"), "pl": float(e.get("amount") or 0),
                     "cf": got if got > EPS else by_tag.get(tag, 0.0), "diff": d,
                     "accounts": e.get("accounts") or []})
        if abs(d) > EPS:
            if abs(got) < EPS:
                # 조정하지 않는 것이 맞는 손익이 있다. 제1007호 20 은 (a) 비현금
                # 항목과 (b) **투자·재무활동 현금흐름과 관련된** 손익만 조정하라고
                # 한다. 그 자산의 현금흐름이 영업이면 처분손익도 영업이라 조정하지
                # 않는다. 기타포괄손익도 조정 대상이 아니다.
                # 다만 그냥 넘어가면 진짜 누락과 구별이 안 되므로 **사유를 적어야**
                # 통과시킨다.
                why = (excl or {}).get(tag)
                if why:
                    res.warn("손익 대사 [%s] 를 조정하지 않았다 — %s"
                             % (e.get("tag"), why))
                    continue
                res.fail("손익 대사 [%s] 가 CF 조정에 없다. 손익계산서 %s. "
                         "투자·재무로 잘못 보냈는지 확인한다. 조정하지 않는 것이 "
                         "맞으면 inputs.조정제외손익 에 사유를 적는다 (%s)"
                         % (e.get("tag"), "{:,.0f}".format(float(e["amount"])),
                            ", ".join(e.get("accounts") or [])[:80]))
            else:
                # 한 태그 안에 조정할 것과 조정하지 않을 것이 섞여 있을 수 있다.
                # 법인세비용에 가산세가 섞이거나, 감가상각비 줄에 현금 지출이
                # 딸려 오는 식이다. 이때는 got 이 0 이 아니라 mismatch 로 떨어져
                # 위의 예외를 못 탄다. 사유를 적었으면 여기서도 통과시킨다.
                # 사유가 없으면 그대로 실패다 — 진짜 누락과 구별해야 한다.
                why = (excl or {}).get(tag)
                if why:
                    res.warn("손익 대사 [%s] 를 일부만 조정했다. 차이 %s — %s"
                             % (e.get("tag"), "{:,.0f}".format(d), why))
                    continue
                msg = ("손익 대사 불일치 [%s]. 손익계산서 %s != CF 조정 %s. 차이 %s"
                       % (e.get("tag"), "{:,.0f}".format(want),
                          "{:,.0f}".format(got), "{:,.0f}".format(d)))
                # 흔한 원인: 엔진이 손익을 사전의 대상 계정에 자동으로 붙였는데(source IS)
                # 배분 파일에도 같은 손익 조정을 다른 계정에 적어 두 번 잡혔다
                same = [x for x in allocs if x.get("group") in ("EXP", "REV")
                        and norm(x.get("tag") or "") == tag]
                auto = [x for x in same if x.get("source") == "IS"]
                mine = [x for x in same if x.get("source") != "IS"]
                if auto and mine and d > EPS:
                    msg += (". 엔진이 손익계산서 금액을 [%s] 에 자동으로 붙였고, 배분 파일에도 같은 "
                            "손익 조정이 [%s] 에 있어 두 번 잡혔다. 배분 파일의 그 줄을 지우거나, 엔진이 "
                            "붙이는 계정([%s])으로 옮긴다(같은 계정에 명시 배분이 있으면 엔진은 자동으로 "
                            "붙이지 않는다)"
                            % (", ".join(dict.fromkeys(x["account"] for x in auto)),
                               ", ".join(dict.fromkeys(x["account"] for x in mine)),
                               ", ".join(dict.fromkeys(x["account"] for x in auto))))
                # 또 흔한 원인: 같은 손익을 나눠 손익계산서에 없는 이름으로 태그했다
                # (「제조원가감가상각비」「유휴자산감가상각비」). 대응 없는 태그의 합이 차이와 같으면 알려 준다
                if d < -EPS:
                    from itertools import combinations
                    orphan = [(k, abs(v)) for k, v in by_tag.items()
                              if abs(v) > EPS and k not in pl_tags and k not in used_alt
                              and not any(k.startswith(p + "(") for p in pl_tags if p)]
                    hit = None
                    for n in range(1, min(3, len(orphan)) + 1):
                        for combo in combinations(orphan, n):
                            if abs(sum(v for _, v in combo) + d) <= EPS:
                                hit = combo
                                break
                        if hit:
                            break
                    if hit:
                        msg += (". 손익계산서에 대응하는 계정이 없는 CF 조정 [%s] 의 합이 이 차이와 같다. 같은 손익을 "
                                "나눈 것이면 태그를 「%s(…)」처럼 괄호를 붙여 적는다(예: 「%s(제조원가 산입분)」). "
                                "대사에서 합쳐지고 공시에서는 나뉜다"
                                % (", ".join(k for k, _ in hit), e.get("tag"), e.get("tag")))
                res.fail(msg)
    for tag, v in sorted(by_tag.items()):
        if tag in used_alt:
            continue
        if abs(v) > EPS and not any(norm(e.get("tag") or "") == tag for e in pl):
            res.warn("CF 조정 [%s] %s 에 대응하는 손익계정이 없다. 명세서에서 온 "
                     "태그면 정상이다" % (tag, "{:,.0f}".format(v)))
    return rows


# 계정 성격과 맞지 않는 그룹. 계정 이름이 아니라 side 로 판단하므로 회사 무관.
ODD_GROUP = {
    "asset": ("FIN_OUT", "FIN_IN"),
    "liability": ("INV_OUT", "INV_IN"),
    "equity": ("INV_OUT", "INV_IN"),
}


def side_group_check(accounts, per_acc, res):
    """계정 성격과 활동이 어울리는지 본다.

    자산이 재무활동에, 부채·자본이 투자활동에 붙으면 대개 분류 오류다. 정상인
    경우도 있어서(자기주식, 리스채권 등) 막지는 않고 눈앞에 놓는다.
    """
    side = {norm(a["account"]): a["side"] for a in accounts}
    odd = []
    for key, items in per_acc.items():
        s = side.get(key)
        bad = ODD_GROUP.get(s, ())
        for x in items:
            if x.get("group") in bad and abs(float(x["amount"])) > EPS:
                odd.append((x.get("account"), s, x.get("group"),
                            x.get("tag") or "", float(x["amount"])))
    for acc, s, g, tag, amt in odd:
        res.warn("[%s] 은 %s 인데 %s 에 배분됐다 (%s %s). 활동 분류를 확인한다"
                 % (acc, {"asset": "자산", "liability": "부채",
                          "equity": "자본"}.get(s, s), g, tag,
                    "{:,.0f}".format(amt)))
    return odd


INVFIN = ("INV_OUT", "INV_IN", "FIN_OUT", "FIN_IN")


def cash_ledger_check(accounts, per_acc, doc, res):
    """현금 원장과 대조한다. 투자·재무로 낸 현금이 진짜 그 계정에서 나갔는가.

    배분과 **완전히 다른 원천**이다. 손익 대사도 계정 성격 검사도 못 잡는
    "현금을 활동 사이에서만 옮기는" 오류를 여기서 본다.

    차이가 곧 오류는 아니다. 경유 계정이면 정상이다. 유형자산을 미지급금으로 사면
    현금은 미지급금을 상대로 나가지만 투자활동 유출로 내는 것이 맞다. 그래서
    막지 않고 대사표로 눈앞에 놓는다. 판단은 사람이 한다.

    원장 계정은 정산표보다 잘게 쪼개져 있다. 정확히 같은 이름을 먼저 붙이고,
    남은 것만 접두 일치로 묶는다. 그래도 안 붙는 것은 따로 알린다.
    """
    led = doc.get("cash_ledger")
    if not led:
        if doc.get("journal_cf"):
            return None          # 분개장 직접법 대사(journal_check)가 이 일을 더 깊게 한다
        res.warn("cash_ledger 가 없어 현금 원장 대사를 못 했다. 활동 사이에서만 "
                 "옮긴 분류 오류는 산술로 안 잡힌다. 분개장이 있으면 cf_map 에 journal "
                 "블록을 넣는다 (cf_journal.py)")
        return None
    wtb = OrderedDict((norm(a["account"]), a["account"]) for a in accounts
                      if not a.get("is_cash"))
    got, unmatched = defaultdict(float), []
    for r in led:
        k = norm(r.get("account"))
        v = float(r.get("cash") or 0)
        if k in wtb:
            got[k] += v
            continue
        best = ""
        for w in wtb:
            if len(w) >= 2 and (k.startswith(w) or w.startswith(k)) \
                    and len(w) > len(best):
                best = w
        if best:
            got[best] += v
        else:
            unmatched.append((r.get("account"), v))

    # **투자·재무로 낸 계정만 본다.** 영업 계정은 원장에 현금이 오가는 것이
    # 당연해서(매출채권 회수, 매입채무 지급) 다 띄우면 노이즈에 묻힌다.
    # 반대 방향(투자·재무인데 영업으로 낸 것)은 전기 공시 대조가 잡는다.
    rows = []
    for key, items in per_acc.items():
        cf = sum(float(x["amount"]) for x in items
                 if x.get("group") in INVFIN)
        if abs(cf) < EPS:
            continue
        lg = got.get(key, 0.0)
        name = items[0].get("account") if items else key
        rows.append({"account": name, "cf": cf, "ledger": lg, "diff": cf - lg})
    rows.sort(key=lambda x: -abs(x["diff"]))

    for r in rows:
        if abs(r["diff"]) <= EPS:
            continue
        if abs(r["ledger"]) < EPS:
            res.warn("[%s] 투자·재무 %s 로 냈는데 원장에는 이 계정을 상대로 오간 "
                     "현금이 없다. 경유 계정인지 확인한다"
                     % (r["account"], "{:,.0f}".format(r["cf"])))
        else:
            res.warn("[%s] 투자·재무 %s vs 원장 현금 %s. 차이 %s. 경유인지 "
                     "분류 오류인지 확인한다"
                     % (r["account"], "{:,.0f}".format(r["cf"]),
                        "{:,.0f}".format(r["ledger"]),
                        "{:,.0f}".format(r["diff"])))
    big = sorted([x for x in unmatched if abs(x[1]) > 1000],
                 key=lambda x: -abs(x[1]))
    for acc, v in big[:8]:
        res.warn("원장 계정 [%s] %s 를 정산표 계정에 못 붙였다. 정산표가 묶어 "
                 "놓은 하위계정이면 정상이다" % (acc, "{:,.0f}".format(v)))
    return {"rows": rows, "unmatched": unmatched}


def journal_check(accounts, doc, act, res):
    """분개장 직접법과 대사한다. journal_cf 가 있을 때만 돈다 (cf_journal.py).

    배분과 **완전히 다른 원천**이다. 분개장은 현금이 실제로 움직인 전표를 갖고 있고,
    cf_journal 은 경유 계정(미지급금·미지급비용·선급금 …)을 거래처 층으로 따라가
    현금을 활동에 붙인다. 그래서 cash_ledger 대사와 달리 경유 계정 탓의 차이가 없다.
    **활동 합계가 다르면 분류가 갈린 것이다.**

    gate 가 fail(기본)이면 현금·활동 합계 차이를 불통과로 본다. 분개장이 불완전하거나
    (기간 일부, 현금 계정 누락) 아직 믿을 수 없으면 cf_map 의 journal.gate 를
    "warn" 으로 둔다. 표시항목 줄 차이와 선입력 초안 차이는 늘 확인 항목이다.
    """
    jc = doc.get("journal_cf")
    if not jc:
        return None
    gate = str(jc.get("gate") or "fail").lower()
    flag = res.fail if gate == "fail" else res.warn
    info = {"gate": gate, "cash": None, "acts": [], "lines": [], "draft": [], "low": 0}

    # 1. 현금 — 분개장 현금 계정 순증감 = 재무상태표 현금 증감
    bs = sum(float(a["cur"]) - float(a["pri"]) for a in accounts if a.get("is_cash"))
    tr = jc.get("translated") or {}
    jcash = (tr.get("cash") or {}).get("change")
    if jcash is None:
        jcash = (jc.get("cash") or {}).get("change")
    if jcash is not None:
        info["cash"] = {"journal": float(jcash), "bs": bs, "diff": float(jcash) - bs}
        if abs(float(jcash) - bs) > EPS:
            flag("분개장 현금 순증감 %s 이 재무상태표 현금 증감 %s 과 다르다. 차이 %s. "
                 "분개장이 기간 전부가 아니거나 현금 계정 이름이 다르다 (journal.cash_accounts)"
                 % (f"{float(jcash):,.0f}", f"{bs:,.0f}", f"{float(jcash) - bs:,.0f}"))

    # 2. 활동 합계 — 두 원천이 같은 현금에 도달해야 분류가 맞다
    tot = jc.get("totals") or {}
    for k in CASH_ACTIVITIES:
        j = float(tot.get(k) or 0)
        i = float(act.get(k) or 0)
        info["acts"].append({"activity": k, "journal": j, "alloc": i, "diff": j - i})
        if abs(j - i) > EPS:
            flag("분개장 직접법 %s %s 이 배분 %s 과 다르다. 차이 %s. 현금귀속표를 이 활동으로 "
                 "걸러 어느 전표가 갈렸는지 본다"
                 % (k + ("활동" if k != "환율" else "효과"), f"{j:,.0f}", f"{i:,.0f}", f"{j - i:,.0f}"))

    # 3. 표시항목 줄 — 투자·재무·직접법. 이름이 달라 갈린 것일 수 있어 확인만 한다
    for x in ((jc.get("compare") or {}).get("lines") or []):
        if abs(float(x.get("diff") or 0)) > EPS:
            info["lines"].append(x)
            res.warn("분개장 표시항목 [%s %s] 분개장 %s vs 배분 %s. 차이 %s"
                     % (x.get("group"), x.get("line"), f"{float(x['direct']):,.0f}",
                        f"{float(x['indirect']):,.0f}", f"{float(x['diff']):,.0f}"))

    # 4. 선입력 — 사람이 명세서에서 넣은 값 vs 분개장 추적 초안
    given = {norm(m.get("account") or ""): m
             for m in ((doc.get("inputs") or {}).get("활동혼합계정") or [])}
    for d in ((jc.get("draft") or {}).get("활동혼합계정") or []):
        g = given.get(norm(d.get("account") or ""))
        dp = 0.0 if d.get("해당없음") else float(d.get("전기말_비영업") or 0)
        dc = 0.0 if d.get("해당없음") else float(d.get("당기말_비영업") or 0)
        if g is None:
            if dp or dc:
                info["draft"].append((d["account"], None, None, dp, dc))
                res.warn("분개장 추적으로 [%s] 에 비영업 잔액(전기말 %s, 당기말 %s)이 보이는데 "
                         "inputs.활동혼합계정 에 없다" % (d["account"], f"{dp:,.0f}", f"{dc:,.0f}"))
            continue
        gp = 0.0 if g.get("해당없음") else float(g.get("전기말_비영업") or 0)
        gc = 0.0 if g.get("해당없음") else float(g.get("당기말_비영업") or 0)
        if abs(gp - dp) > EPS or abs(gc - dc) > EPS:
            info["draft"].append((d["account"], gp, gc, dp, dc))
            res.warn("분개장 선입력 초안 [%s] 비영업 잔액 전기말 %s·당기말 %s 가 inputs "
                     "(%s·%s) 와 다르다. 명세서와 전표 중 어느 쪽이 맞는지 본다"
                     % (d["account"], f"{dp:,.0f}", f"{dc:,.0f}", f"{gp:,.0f}", f"{gc:,.0f}"))

    # 5. 낮은 신뢰 조각 — 합계가 맞아도 사람이 본다
    low = jc.get("low_confidence") or []
    info["low"] = len(low)
    if low:
        res.warn("분개장 현금 조각 %d개(합계 %s)는 기본값·적요로 성격을 정했다. 현금귀속표의 "
                 "노란 줄을 본다" % (len(low), f"{sum(abs(float(x.get('amount') or 0)) for x in low):,.0f}"))
    return info


def consolidation_check(doc, res):
    """연결현금흐름표 산술 게이트. consolidation 블록이 있을 때만 돈다.

    연결의 항등식은 별도의 "계정별 검증 = 0" 과 다르다. **연결실체의 현금은
    단순합산 현금과 같다.** 내부거래 제거는 활동 사이의 재배열일 뿐이므로
    Σ연결조정 = 0 이어야 한다. 지배력 취득·상실 연도만 그 효과만큼 예외이고,
    그 금액은 명시적으로 적어야 한다.

    입력:
      "consolidation": {
        "simple_sum": {"기초현금": ..., "기말현금": ..., "당기순이익": ...},
        "연결당기순이익": ...,
        "지배력변동_현금효과": 0,     # 취득한 현금 - 상실한 현금. 없으면 0
        "adjustments": [
          {"item": "배당금 제거", "activity": "영업", "amount": -24000,
           "counter": "재무활동 배당금 지급", "counter_amount": 24000,
           "basis": "..."}
        ]
      }
    조정 한 건마다 상대 금액(counter)을 요구한다. 한쪽만 넣으면 순현금이 변해 버린다.
    """
    c = doc.get("consolidation")
    if not c:
        return None
    adjs = c.get("adjustments") or []
    total = 0.0
    for a in adjs:
        amt = float(a.get("amount") or 0)
        cnt = float(a.get("counter_amount") or 0)
        total += amt + cnt
        if not str(a.get("basis") or "").strip():
            res.fail("연결조정에 근거가 없다: %s" % a.get("item"))
        if abs(amt + cnt) > EPS and not a.get("단편허용"):
            res.fail("연결조정 [%s] 의 가산과 차감이 같지 않다. %s + %s = %s. "
                     "순현금흐름을 바꾸는 조정은 없다. 상대 계정을 찾아 넣거나, "
                     "지배력 변동 효과면 단편허용: true 와 사유를 적는다"
                     % (a.get("item"), f"{amt:,.0f}", f"{cnt:,.0f}",
                        f"{amt + cnt:,.0f}"))
    shift = float(c.get("지배력변동_현금효과") or 0)
    if abs(total - shift) > EPS:
        res.fail("Σ연결조정(%s) != 지배력변동 현금효과(%s). 차이 %s. "
                 "내부거래 제거만 있다면 합계는 0 이어야 한다"
                 % (f"{total:,.0f}", f"{shift:,.0f}", f"{total - shift:,.0f}"))
    ss = c.get("simple_sum") or {}
    ni_cons = c.get("연결당기순이익")
    ni_ss = ss.get("당기순이익")
    ni_adj = sum(float(a.get("amount") or 0) for a in adjs
                 if norm(a.get("activity") or "") == "당기순이익")
    if ni_cons is not None and ni_ss is not None:
        got = float(ni_ss) + ni_adj
        if abs(got - float(ni_cons)) > EPS:
            res.fail("단순합산 당기순이익(%s) + 손익조정(%s) = %s 이 "
                     "연결당기순이익(%s)과 다르다. 차이 %s"
                     % (f"{float(ni_ss):,.0f}", f"{ni_adj:,.0f}", f"{got:,.0f}",
                        f"{float(ni_cons):,.0f}", f"{got - float(ni_cons):,.0f}"))
    return {"n": len(adjs), "total": total, "shift": shift}


def inputs_check(accounts, per_acc, doc, res):
    """작성자가 먼저 넣어야 하는 것을 넣었는지 본다.

    **원장을 아무리 뒤져도 안 나오는 정보가 있다.** 회계정책(전기 공시 현금흐름표에만
    있다)과 활동 혼합 계정의 성격별 잔액(계정별잔액명세서에만 있다)이 그것이다.
    이것을 묻지 않고 지나가면 배분은 닫히는데 활동이 틀린 현금흐름표가 완성된다.
    침묵이 곧 오류가 되므로, 답이 없으면 통과시키지 않는다.
    `{"해당없음": true}` 로 명시적으로 없다고 답할 수는 있다.
    """
    inp = doc.get("inputs")
    need = []
    for a in accounts:
        if a.get("is_cash"):
            continue
        if abs(debit_change(a)) < EPS and not per_acc.get(norm(a["account"])):
            continue
        for k in MIXED_HINT:
            if k in a["account"]:
                need.append((a["account"], k))
                break

    if inp is None:
        msg = ("inputs 가 없다. 원장에 없는 정보는 작성자가 넣어야 한다. "
               "회계정책(전기 공시 현금흐름표)과 활동 혼합 계정의 성격별 잔액"
               "(계정별잔액명세서)이다. `cf_inputs_템플릿.json` 을 채운다")
        if need:
            msg += (". 물어야 할 계정: "
                    + ", ".join(n for n, _ in need))
        res.fail(msg)
        return None

    pol = inp.get("회계정책") or {}
    gaap = (pol.get("기준") or "").lower().replace("-", "")
    # cf_map 쪽은 "ifrs" 표기를 써 왔다. 두 표기를 모두 받는다.
    # kifrs1118 은 제1118호가 고친 제1007호(이자·배당 수취 투자, 지급 재무)를 쓴다는 뜻이다
    if gaap not in ("kifrs", "ifrs", "kgaap", "kifrs1118", "ifrs1118"):
        res.fail("inputs.회계정책.기준 은 kifrs(=ifrs), kifrs1118 또는 kgaap 이어야 한다")
    POLICY = ["이자의 수취", "이자의 지급", "배당금의 수취",
              "배당금의 지급", "법인세의 납부"]
    for k in POLICY:
        if not str(pol.get(k) or "").strip():
            res.fail("inputs.회계정책 에 '%s' 가 없다. 제1007호 문단 31 은 매 기간 "
                     "일관성을 요구한다. 전기 공시 현금흐름표를 보고 넣는다" % k)
    if not str(pol.get("근거") or "").strip():
        res.fail("inputs.회계정책.근거 가 없다. 어느 재무제표에서 읽었는지 적는다")

    mixed = {norm(m.get("account") or ""): m
             for m in (inp.get("활동혼합계정") or [])}
    rows = []
    for name, hint in need:
        m = mixed.get(norm(name))
        if m is None:
            res.fail("활동 혼합 계정 [%s] 의 성격별 잔액이 inputs 에 없다. %s. "
                     "없으면 {\"account\":\"%s\",\"해당없음\":true} 로 명시한다"
                     % (name, MIXED_HINT[hint], name))
            continue
        if m.get("해당없음"):
            rows.append({"account": name, "none": True,
                         "basis": m.get("근거") or ""})
            continue
        if not str(m.get("근거") or "").strip():
            res.fail("활동 혼합 계정 [%s] 에 근거가 없다. 어느 명세서를 봤는지 적는다"
                     % name)
        pri = float(m.get("전기말_비영업") or 0)
        cur = float(m.get("당기말_비영업") or 0)
        # 확인 못 한 것을 0 으로 단정하면 그것이 곧 오류다. 그대로 띄운다.
        note = str(m.get("미확인") or "").strip()
        if note:
            res.warn("활동 혼합 계정 [%s] 에 확인 못 한 부분이 있다: %s" % (name, note))
        rows.append({"account": name, "none": False, "pri": pri, "cur": cur,
                     "kind": m.get("성격") or "", "basis": m.get("근거") or "",
                     "note": note})
    for m in (inp.get("활동혼합계정") or []):
        if norm(m.get("account") or "") not in set(norm(n) for n, _ in need):
            res.warn("inputs 의 [%s] 은 정산표에서 움직이지 않는 계정이다"
                     % m.get("account"))
    return {"policy": pol, "mixed": rows,
            "unresolved": inp.get("미확인") or []}


def mixed_reconcile(accounts, per_acc, doc, res):
    """활동 혼합 계정의 성격별 잔액(inputs)과 배분을 대사한다.

    inputs.활동혼합계정 에 비영업(투자·재무) 잔액을 적어 놓고도 배분에서는 그 계정을 전부
    운전자본으로 닫을 수 있다. 미지급금에 당기말 설비 미지급 136,000,000 이 있다고 적었는데
    비현금 대체 없이 유형자산 취득을 전액 현금 유출로 낸 경우가 그렇다. 계정 항등식은 닫히므로
    이 대사가 아니면 안 잡힌다.

    그 계정 안의 비영업 잔액에도 같은 항등식이 선다.
        자산       Σ(투자·재무·비현금 배분) = 전기말 - 당기말
        부채·자본  Σ(투자·재무·비현금 배분) = 당기말 - 전기말
    성격이 이자성·배당성인 것은 여기서 보지 않는다. 그 현금은 기준과 정책에 따라 직접법 줄이
    되기도 하고(K-IFRS) 운전자본에 남기도 하며(일반기업회계기준), 직접법 대사(direct_checks)가
    따로 본다.
    """
    by = {norm(a["account"]): a for a in accounts}
    rows = []
    for m in ((doc.get("inputs") or {}).get("활동혼합계정") or []):
        a = by.get(norm(m.get("account") or ""))
        if a is None or m.get("해당없음"):
            continue
        kind = str(m.get("성격") or "")
        if "이자" in kind or "배당" in kind:
            continue
        try:
            pri = float(m.get("전기말_비영업") or 0)
            cur = float(m.get("당기말_비영업") or 0)
        except (TypeError, ValueError):
            res.fail("활동 혼합 계정 [%s] 의 전기말_비영업·당기말_비영업 이 숫자가 아니다" % a["account"])
            continue
        got = sum(float(x["amount"]) for x in per_acc.get(norm(a["account"]), [])
                  if x.get("group") in ("INV_OUT", "INV_IN", "FIN_OUT", "FIN_IN", "NC_DR", "NC_CR"))
        want = (pri - cur) if a["side"] == "asset" else (cur - pri)
        rows.append({"account": a["account"], "want": want, "got": got})
        if abs(got - want) > EPS:
            res.fail("활동 혼합 계정 [%s] 대사 불일치. inputs 에 적은 비영업 잔액이 %s -> %s 이면 이 계정의 "
                     "투자·재무·비현금 배분 합은 %s 이어야 하는데 %s 다 (차이 %s). 당기 취득분 미지급 잔액은 "
                     "비현금(NC) 짝으로, 전기 미지급분 지급은 투자·재무 유출로 적었는지 본다. 잔액을 잘못 "
                     "적었으면 inputs 를 고친다"
                     % (a["account"], f"{pri:,.0f}", f"{cur:,.0f}",
                        f"{want:,.0f}", f"{got:,.0f}", f"{got - want:,.0f}"))
    return rows


def direct_method_check(allocs, doc, res):
    """직접법 대사. 손익·잔액에서 쌓아 올린 산출액 = 그 태그의 DIR 배분 합계.

    **이 검증이 없으면 게이트가 반쪽이다.** 계정별 항등식은 미지급비용 한 행 안에서
    직접법(DIR)과 운전자본(WC)이 서로를 메워도 0 이 된다. 그래서 이자지급액이
    틀려도 계정 검증과 3활동 합계는 멀쩡히 통과한다.

    산출액은 손익계산서와 계정별잔액명세서에서 독립적으로 쌓아 올린 값이라
    배분과 다른 원천이다. 두 원천이 만나야 그 라인이 확정된다.
    """
    dir_by_tag = defaultdict(float)
    for x in allocs:
        if x.get("group") == "DIR":
            dir_by_tag[x.get("tag") or "(태그 없음)"] += float(x["amount"])
    if not dir_by_tag:
        return None

    checks = doc.get("direct_checks")
    if not checks:
        res.fail("직접법(DIR) 배분이 %d개 항목에 있는데 direct_checks 가 없다. "
                 "손익과 계정별잔액명세서로 산출액을 쌓아 대사해야 한다: %s"
                 % (len(dir_by_tag), ", ".join(sorted(dir_by_tag))))
        return None

    rows, seen = [], set()
    for c in checks:
        tag = c.get("tag")
        if tag is None or "computed" not in c:
            res.fail("direct_checks 항목에 tag 와 computed 가 있어야 한다: %s" % c)
            continue
        if not str(c.get("basis") or "").strip():
            res.fail("직접법 대사에 근거가 없다: %s" % tag)
        seen.add(tag)
        tagged = dir_by_tag.get(tag, 0.0)
        comp = float(c["computed"])
        d = comp - tagged
        if abs(d) > EPS:
            res.fail("직접법 대사 불일치 [%s]. 산출액 %s != 태그 합계 %s. 차이 %s"
                     % (tag, f"{comp:,.0f}", f"{tagged:,.0f}", f"{d:,.0f}"))
        rows.append({"tag": tag, "computed": comp, "tagged": tagged, "diff": d,
                     "build_up": c.get("build_up") or []})

    for tag in sorted(set(dir_by_tag) - seen):
        res.fail("직접법 항목 [%s] 에 대사가 없다. 배분 합계 %s"
                 % (tag, f"{dir_by_tag[tag]:,.0f}"))
    return rows


CASH_GROUPS = ("INV_OUT", "INV_IN", "FIN_OUT", "FIN_IN")


def judgment_summary(accounts, per_acc, res):
    """분류 판단 요약. 산술로 안 잡히는 것만 골라 사람 앞에 놓는다.

    검증기는 배분이 닫혔는지만 본다. 활동을 가르는 판단(비현금이냐 현금이냐,
    영업이냐 투자냐, 총액이냐 순액이냐)은 통과해도 틀릴 수 있다. 그래서 그런
    판단만 뽑아 근거와 함께 보여준다.

    자동 경고 하나: **경유 계정**.
    비현금거래로 분류했는데 그 짝의 다른 쪽 계정이 당기 중 현금 유출입도 가졌다면,
    그 자산은 실물 투자가 아니라 자금이 스쳐 간 통로일 수 있다. 그러면 비현금이
    아니라 현금 유출입 총액으로 봐야 한다. 예: 예금을 경유해 차입금을 갚은 거래는
    비현금으로 잘못 분류하기 쉽다.
    """
    groups = {}
    for a in accounts:
        key = norm(a["account"])
        groups[key] = set(x.get("group") for x in per_acc[key])

    nc_by_tag = defaultdict(list)
    dir_rows, boundary = [], []
    for a in accounts:
        key = norm(a["account"])
        for x in per_acc[key]:
            g = x.get("group")
            if g in ("NC_DR", "NC_CR"):
                nc_by_tag[x.get("tag") or "(태그 없음)"].append((a["account"], x))
            elif g == "DIR":
                dir_rows.append((a["account"], x))
        gs = groups[key]
        if (gs & set(CASH_GROUPS)) and ("WC" in gs):
            boundary.append(a["account"])

    # 경유 계정의 지문은 좁다. **현금을 넣어 만든 것을 같은 기간에 비현금으로
    # 빼낸 경우**다. 자산이면 현금 유출(INV_OUT)로 취득한 것이 비현금 대변으로
    # 빠지고, 부채·자본이면 현금 유입(FIN_IN)으로 만든 것이 비현금 차변으로 빠진다.
    # 처분자산 누계액 제거나 유동성 대체는 이 지문에 안 걸린다.
    side_of = {norm(a["account"]): a["side"] for a in accounts}
    conduit = []
    for tag, items in nc_by_tag.items():
        # 부채끼리만 오간 비현금(장기차입금 -> 유동성장기부채 같은 유동성 대체)은 재분류다.
        # 같은 기간에 새로 차입한 계정이어도 현금이 스쳐 간 것이 아니다
        if items and all(side_of.get(norm(nm)) == "liability" for nm, _x in items):
            continue
        risky = []
        for nm, x in items:
            gs, sd = groups[norm(nm)], side_of[norm(nm)]
            amt = float(x["amount"])
            if sd == "asset" and amt > 0 and "INV_OUT" in gs:
                risky.append(nm)
            elif sd != "asset" and amt < 0 and "FIN_IN" in gs:
                risky.append(nm)
        if risky:
            conduit.append((tag, risky, items))
            res.warn("비현금거래 [%s] 의 %s 은 당기 중 현금으로 취득(조달)된 뒤 "
                     "비현금으로 빠졌다. 자금이 스쳐 간 경유 계정이면 비현금이 "
                     "아니라 현금 유출입 총액으로 표시해야 한다. 확인할 것"
                     % (tag, ", ".join(risky)))
    return {"nc": nc_by_tag, "dir": dir_rows, "boundary": boundary,
            "conduit": conduit}


# 증가와 감소의 원인이 다른 계정. 순증감을 운전자본으로 흘려보내면 틀린다.
# 계정 이름이 아니라 **주제어**다 (회사 무관). 답은 사람이 원장을 보고 넣는다.
PARTIAL_HINT = ("주식선택권", "상각누계액", "할인발행차금", "할증발행차금",
                "현재가치할인차금", "전환권조정", "신주인수권조정")
# 차입원가를 자본화할 수 있는 자산의 이름 조각. 늘었고 이자 배분이 있으면 묻는다.
QUALIFYING_HINT = ("건설중인", "개발비", "적격자산", "미완성", "제작중")


def partial_account_hint(accounts, per_acc, res):
    """증가·감소 원인이 다른 계정에 명시 배분이 없으면 경고한다.

    미지급금·미수금 등은 inputs 로 강제한다(inputs_check). 여기서는 그 밖의 것 —
    주식선택권(증가만 급여), 감가상각누계액(감소는 처분), 발행차금(상각만 이자) —
    이 배분 없이 지나가는지 본다. 잔여가 운전자본으로 가면 산술은 다 통과한다.
    """
    hit = []
    for a in accounts:
        if a.get("is_cash"):
            continue
        e = debit_change(a)
        if abs(e) < EPS:
            continue
        nm = a["account"]
        if not any(k in nm for k in PARTIAL_HINT):
            continue
        gs = set(x.get("group") for x in per_acc.get(norm(nm), []))
        if gs - {"WC"}:
            continue
        hit.append(nm)
        res.warn("부분관련 계정 [%s] E=%s 에 명시 배분이 없다. 증가와 감소의 원인이 "
                 "달라 순증감을 쓸 수 없는 계정이다. 어느 쪽이 손익·비현금·재무인지 "
                 "갈라 적는다" % (nm, "{:,.0f}".format(e)))
    return hit


def capitalized_interest_hint(accounts, per_acc, res):
    """적격자산 후보가 늘었고 이자 배분이 있으면 자본화 차입원가를 묻는다.

    제1007호 32: 지급이자는 자본화 여부와 관계없이 총지급액을 공시한다. 자본화분은
    손익계산서 이자비용에 없고 자산에 들어가 있어 잔액만 보면 놓친다. 이자지급이
    그만큼 과소, 취득 유출이 그만큼 과대가 되는데 3활동 합계는 맞는다.
    """
    has_interest = any("이자" in norm(x.get("tag") or "")
                       for items in per_acc.values() for x in items)
    if not has_interest:
        return []
    hit = []
    for a in accounts:
        if a.get("is_cash") or a.get("side") != "asset":
            continue
        nm = a["account"]
        if not any(k in nm for k in QUALIFYING_HINT):
            continue
        e = debit_change(a)
        if e <= EPS:
            continue
        hit.append(nm)
        res.warn("적격자산 후보 [%s] 가 %s 늘었다. 자본화 차입원가가 있으면 이자지급 "
                 "총액에 넣고 취득 유출에서 뺀다. 없으면 inputs.미확인 에 근거와 함께 "
                 "'자본화 없음'을 적는다" % (nm, "{:,.0f}".format(e)))
    return hit


def verify(doc):
    res = Result()
    accounts = doc.get("accounts") or []
    allocs = doc.get("allocations") or []
    if not accounts:
        res.fail("accounts 가 비어 있다")
        return res, {}

    by_name = {}
    for a in accounts:
        for k in ("account", "side", "cur", "pri"):
            if k not in a:
                res.fail("계정 항목에 %s 가 없다: %s" % (k, a))
                return res, {}
        if a["side"] not in ("asset", "liability", "equity"):
            res.fail("side 는 asset/liability/equity 여야 한다: %s" % a["account"])
        a.setdefault("is_cash", False)
        key = norm(a["account"])
        if key in by_name:
            res.fail("계정과목이 중복된다: %s. 합치거나 이름을 구분한다" % a["account"])
        by_name[key] = a

    # ---------------------------------------------------------- 배분 적재
    per_acc = defaultdict(list)
    for x in allocs:
        key = norm(x.get("account"))
        if key not in by_name:
            res.fail("배분의 계정을 accounts 에서 못 찾았다: %s" % x.get("account"))
            continue
        if x.get("group") not in GROUPS:
            res.fail("모르는 group: %s (%s)" % (x.get("group"), x.get("account")))
            continue
        if not str(x.get("basis") or "").strip():
            res.warn("근거 없음: %s / %s %s"
                     % (x.get("account"), x.get("group"),
                        f"{float(x.get('amount', 0)):,.0f}"))
        per_acc[key].append(x)

    # ---------------------------------------------------------- 1. 계정별
    unexplained = []
    for a in accounts:
        if a["is_cash"]:
            continue
        key = norm(a["account"])
        e = debit_change(a)
        s = sum(float(x["amount"]) for x in per_acc[key])
        resid = -e - s
        if abs(resid) > EPS:
            unexplained.append({"account": a["account"], "E": e,
                                "allocated": s, "residual": resid})
    if unexplained:
        res.fail("계정별 배분이 닫히지 않았다: %d개 계정" % len(unexplained))

    # ---------------------------------------------------------- 2. 활동별
    g = defaultdict(float)
    for x in allocs:
        if x.get("group") in GROUPS:
            g[x["group"]] += float(x["amount"])
    act = defaultdict(float)
    for name, (activity, _) in GROUPS.items():
        act[activity] += g[name]
    cash = sum(a["cur"] - a["pri"] for a in accounts if a["is_cash"])
    three = sum(act[k] for k in CASH_ACTIVITIES)
    gap = three - cash
    if abs(gap) > EPS:
        res.fail("영업+투자+재무+환율(%s) 과 현금및현금성자산 증감(%s) 이 %s 만큼 다르다"
                 % (f"{three:,.0f}", f"{cash:,.0f}", f"{gap:,.0f}"))

    # ---------------------------------------------------------- 3. 비현금 대차
    # 비현금거래는 재무상태표 안에서 차변·대변이 짝을 이룬다. 합이 0 이 아니면
    # 한쪽만 적은 것이다 (편면분개). 이건 산술로 잡힌다.
    nc = g["NC_DR"] + g["NC_CR"]
    if abs(nc) > EPS:
        res.fail("비현금거래 차변·대변 합이 %s 다. 0 이어야 한다. 한쪽만 적은 "
                 "항목이 있다" % f"{nc:,.0f}")
    if abs(g["MERGE"]) > EPS:
        res.warn("합병승계 합이 %s 다. 승계 자산·부채를 양쪽 다 적었는지 본다"
                 % f"{g['MERGE']:,.0f}")
    if abs(g["ADJ"]) > EPS:
        res.warn("기타 변동(ADJ)에 %s 가 남아 있다. 거래유형을 특정하지 못한 "
                 "증감이므로 원장·명세서로 분해한다" % f"{g['ADJ']:,.0f}")

    # ---------------------------------------------------------- 4. 대차검증
    for which, label in (("cur", "당기말"), ("pri", "전기말")):
        asset = sum(a[which] for a in accounts if a["side"] == "asset")
        liab = sum(a[which] for a in accounts if a["side"] == "liability")
        eq = sum(a[which] for a in accounts if a["side"] == "equity")
        d = asset - liab - eq
        if abs(d) > EPS:
            res.fail("%s 대차가 %s 만큼 안 맞는다. 자산 %s / 부채 %s / 자본 %s. "
                     "정산표에서 계정을 덜 읽었거나 소계행이 섞였다"
                     % (label, f"{d:,.0f}", f"{asset:,.0f}", f"{liab:,.0f}",
                        f"{eq:,.0f}"))

    # ---------------------------------------------------------- 5. 이익잉여금
    re_info = retained_earnings_check(accounts, per_acc, doc.get("meta") or {}, res)

    # ---------------------------------------------------------- 판단 요약
    judg = judgment_summary(accounts, per_acc, res)
    partial_account_hint(accounts, per_acc, res)
    capitalized_interest_hint(accounts, per_acc, res)

    # ------------------------------------------------- 5-1. 손익 대사 (분류)
    pl_info = pl_reconcile(allocs, doc, res)
    odd = side_group_check(accounts, per_acc, res)

    # ------------------------------------------------- 5-1-1. 연결 (있으면)
    cons_info = consolidation_check(doc, res)

    # ------------------------------------------------- 5-1-2. 현금 원장 대사
    cash_info = cash_ledger_check(accounts, per_acc, doc, res)
    journal_info = journal_check(accounts, doc, act, res)

    # ---------------------------------------------------------- 5-2. 선입력
    inputs_info = inputs_check(accounts, per_acc, doc, res)
    mixed_info = mixed_reconcile(accounts, per_acc, doc, res)

    # ---------------------------------------------------------- 6. 직접법 대사
    direct_info = direct_method_check(allocs, doc, res)

    # ---------------------------------------------------------- 7. FCTR (연결)
    fctr_info = fctr_check(accounts, res)

    stats = {"groups": dict(g), "activities": dict(act), "cash": cash,
             "three": three, "gap": gap, "unexplained": unexplained,
             "per_acc": per_acc, "re": re_info, "fctr": fctr_info,
             "judg": judg, "inputs": inputs_info,
             "pl": pl_info, "odd": odd, "cash_ledger": cash_info,
             "journal": journal_info, "consolidation": cons_info,
             "direct": direct_info, "mixed": mixed_info,
             "class_checked": bool(doc.get("journal_cf") or doc.get("cash_ledger"))}
    return res, stats


def lines(allocs, group):
    """표시항목별 집계. 공시 현금흐름표가 이걸 그대로 쓴다."""
    d = defaultdict(float)
    for x in allocs:
        if x.get("group") == group:
            d[x.get("tag") or "(태그 없음)"] += float(x["amount"])
    return sorted(d.items(), key=lambda t: -abs(t[1]))


def report(doc, res, stats):
    out = []
    meta = doc.get("meta") or {}
    out.append("%s   %s / %s" % (meta.get("entity", ""), meta.get("pri_end", ""),
                                 meta.get("cur_end", "")))
    out.append("=" * 62)
    a = stats["activities"]
    for k in CASH_ACTIVITIES:
        out.append("%-10s %24s" % (k + "활동" if k != "환율" else "환율효과",
                                   f"{a[k]:,.0f}"))
    out.append("-" * 62)
    out.append("%-10s %24s" % ("합계", f"{stats['three']:,.0f}"))
    out.append("%-10s %24s" % ("현금 증감", f"{stats['cash']:,.0f}"))
    out.append("%-10s %24s   %s" % ("차이", f"{stats['gap']:,.0f}",
                                    "PASS" if abs(stats["gap"]) < EPS else "FAIL"))

    if stats["unexplained"]:
        out.append("")
        out.append("배분이 닫히지 않은 계정 %d개" % len(stats["unexplained"]))
        out.append("  %-30s %18s %18s" % ("계정과목", "잔액 증감(E)", "미설명"))
        for x in sorted(stats["unexplained"], key=lambda z: -abs(z["residual"])):
            out.append("  %-30s %18s %18s"
                       % (x["account"][:30], f"{x['E']:,.0f}",
                          f"{x['residual']:,.0f}"))

    r = stats.get("re")
    if r:
        out.append("")
        out.append("이익잉여금 대사")
        out.append("  %-30s %18s" % ("당기순이익", f"{r['ni']:,.0f}"))
        for x in r["items"]:
            out.append("  %-30s %18s"
                       % ("  " + (x.get("tag") or x.get("group") or "자본 직접대체"),
                          f"{float(x['amount']):,.0f}"))
        out.append("  %-30s %18s" % ("자본 직접대체 소계", f"{r['transfers']:,.0f}"))
        out.append("  %-30s %18s" % ("%s 증감" % r["account"][:22],
                                     f"{r['delta']:,.0f}"))
        d = r["ni"] + r["transfers"] - r["delta"]
        out.append("  %-30s %18s   %s" % ("차이", f"{d:,.0f}",
                                          "OK" if abs(d) < EPS else "FAIL"))

    dm = stats.get("direct")
    if dm:
        out.append("")
        out.append("직접법 대사 (산출액 = 태그 합계)")
        out.append("  %-24s %18s %18s %14s" % ("항목", "산출액", "태그 합계", "차이"))
        for x in dm:
            out.append("  %-24s %18s %18s %14s   %s"
                       % (x["tag"][:24], f"{x['computed']:,.0f}",
                          f"{x['tagged']:,.0f}", f"{x['diff']:,.0f}",
                          "OK" if abs(x["diff"]) < EPS else "FAIL"))
            for b in x["build_up"]:
                out.append("      %-30s %18s"
                           % (str(b.get("item"))[:30],
                              f"{float(b.get('amount', 0)):,.0f}"))

    f = stats.get("fctr")
    if f:
        out.append("")
        out.append("해외사업장환산차이(FCTR) 자본 대사")
        out.append("  %-30s %18s" % ("자산 환산효과", f"{f['asset']:,.0f}"))
        out.append("  %-30s %18s" % ("부채·자본 환산효과", f"{f['le']:,.0f}"))
        out.append("  %-30s %18s" % ("순액", f"{f['net']:,.0f}"))
        out.append("  %-30s %18s" % (f["capital"][:30] + " 증감",
                                     f"{f['delta']:,.0f}"))
        out.append("  %-30s %18s   %s" % ("차이", f"{f['net'] - f['delta']:,.0f}",
                                          "OK" if abs(f["net"] - f["delta"]) < EPS
                                          else "FAIL"))

    plr = stats.get("pl")
    if plr:
        bad = [x for x in plr if abs(x["diff"]) > EPS]
        out.append("")
        out.append("=" * 62)
        out.append("손익계산서 대사  (분류 오류를 잡는 유일한 산술 장치)")
        out.append("=" * 62)
        out.append("  %-24s %16s %16s %14s" % ("태그", "손익계산서", "CF 조정", "차이"))
        for x in plr:
            out.append("  %-24s %16s %16s %14s%s"
                       % (str(x["tag"])[:24], f"{x['pl']:,.0f}", f"{x['cf']:,.0f}",
                          f"{x['diff']:,.0f}", "  <-- 확인" if abs(x["diff"]) > EPS else ""))
        if not bad:
            out.append("  전 항목 일치. 손익조정이 투자·재무에 섞이지 않았다")

    cl = stats.get("cash_ledger")
    if cl and cl["rows"]:
        out.append("")
        out.append("=" * 62)
        out.append("현금 원장 대사  (배분과 다른 원천. 차이가 곧 오류는 아니다)")
        out.append("=" * 62)
        out.append("  %-24s %17s %17s %15s" % ("계정", "투자·재무 배분", "원장 현금", "차이"))
        for x in cl["rows"][:25]:
            out.append("  %-24s %17s %17s %15s%s"
                       % (str(x["account"])[:24], f"{x['cf']:,.0f}",
                          f"{x['ledger']:,.0f}", f"{x['diff']:,.0f}",
                          "  <-- 확인" if abs(x["diff"]) > EPS else ""))
        out.append("  차이는 대개 경유 계정이다. 미지급금으로 산 유형자산은 현금이")
        out.append("  미지급금을 상대로 나가지만 투자활동 유출로 내는 것이 맞다")

    jn = stats.get("journal")
    if jn:
        out.append("")
        out.append("=" * 62)
        out.append("분개장 직접법 대사  (배분과 다른 원천. 경유 계정까지 따라갔다)")
        out.append("=" * 62)
        out.append("  %-10s %18s %18s %14s" % ("활동", "분개장", "배분", "차이"))
        for x in jn["acts"]:
            out.append("  %-10s %18s %18s %14s   %s"
                       % (x["activity"], f"{x['journal']:,.0f}", f"{x['alloc']:,.0f}",
                          f"{x['diff']:,.0f}", "OK" if abs(x["diff"]) < EPS else
                          ("FAIL" if jn["gate"] == "fail" else "확인")))
        if jn["cash"]:
            c = jn["cash"]
            out.append("  %-10s %18s %18s %14s   %s"
                       % ("현금 증감", f"{c['journal']:,.0f}", f"{c['bs']:,.0f}",
                          f"{c['diff']:,.0f}", "OK" if abs(c["diff"]) < EPS else "확인"))
        if jn["lines"]:
            out.append("  표시항목 줄 차이 %d개 (확인 항목에 적었다)" % len(jn["lines"]))
        else:
            out.append("  투자·재무·직접법도 표시항목마다 일치")
        if jn["draft"]:
            out.append("  선입력 초안과 다른 계정: %s" % ", ".join(d[0] for d in jn["draft"]))
        if jn["low"]:
            out.append("  기본값·적요로 성격을 정한 조각 %d개 — 현금귀속표 노란 줄" % jn["low"])

    inp = stats.get("inputs")
    if inp:
        out.append("")
        out.append("=" * 62)
        out.append("작성자 선입력  (원장에 없다. 사람이 넣은 것이다)")
        out.append("=" * 62)
        pol = inp["policy"]
        out.append("  회계정책 [%s]  근거: %s"
                   % (pol.get("기준", ""), pol.get("근거", "")))
        for k in ("이자의 수취", "이자의 지급", "배당금의 수취",
                  "배당금의 지급", "법인세의 납부"):
            if pol.get(k):
                out.append("    %-12s %s" % (k, pol[k]))
        if pol.get("순액표시항목"):
            out.append("    %-12s %s" % ("순액 표시",
                                         ", ".join(pol["순액표시항목"])))
        if inp["mixed"]:
            out.append("")
            out.append("  활동 혼합 계정의 비영업 잔액 (KICPA-2022-25·26)")
            for m in inp["mixed"]:
                if m["none"]:
                    out.append("    %-16s 해당 없음   %s"
                               % (m["account"][:16], m["basis"][:34]))
                else:
                    out.append("    %-16s 전기말 %14s  당기말 %14s  %s"
                               % (m["account"][:16], f"{m['pri']:,.0f}",
                                  f"{m['cur']:,.0f}", (m["kind"] or "")[:16]))
                    if m.get("note"):
                        out.append("      확인 못 한 것: %s" % m["note"])
        if inp["unresolved"]:
            out.append("")
            out.append("  작성자가 미확인으로 남긴 것")
            for u in inp["unresolved"]:
                out.append("    - %s" % u)

    j = stats.get("judg")
    if j and (j["nc"] or j["dir"] or j["boundary"]):
        out.append("")
        out.append("=" * 62)
        out.append("분류 판단 요약  (산술로는 안 잡힌다. 사람이 봐야 한다)")
        out.append("=" * 62)
        if j["conduit"]:
            out.append("")
            out.append("[경유 계정 의심] 비현금으로 뒀는데 그 계정에 현금 유출입도 있다")
            for tag, risky, items in j["conduit"]:
                out.append("  %s" % tag)
                for nm, x in items:
                    mark = " <- 현금활동 있음" if nm in risky else ""
                    out.append("    %-24s %18s%s"
                               % (nm[:24], f"{float(x['amount']):,.0f}", mark))
        if j["nc"]:
            out.append("")
            out.append("[비현금거래로 뺀 것] 현금흐름표에 안 나온다")
            for tag, items in sorted(j["nc"].items()):
                # 차변·대변이 같은 태그로 짝을 이루면 대변(양수) 합이 거래금액이다.
                pos = sum(float(x["amount"]) for _, x in items
                          if float(x["amount"]) > 0)
                neg = sum(-float(x["amount"]) for _, x in items
                          if float(x["amount"]) < 0)
                pair = "" if abs(pos - neg) < EPS else "   짝 없음. 태그를 맞춘다"
                out.append("  %-30s %18s%s"
                           % (tag[:30], f"{max(pos, neg):,.0f}", pair))
        if j["dir"]:
            out.append("")
            out.append("[직접법 별도 표시] 회계정책 선택 항목. 전기 공시와 대사할 것")
            for nm, x in j["dir"]:
                out.append("  %-16s %-20s %18s"
                           % (nm[:16], str(x.get("tag"))[:20],
                              f"{float(x['amount']):,.0f}"))
        if j["boundary"]:
            out.append("")
            out.append("[영업·투자·재무 경계] 한 계정에 영업과 투자·재무가 함께 있다")
            for nm in j["boundary"]:
                out.append("  %s" % nm)
        out.append("")
        out.append("위 항목은 전기 공시 현금흐름표와 표시방법이 같은지 반드시 대사한다.")

    out.append("")
    out.append("표시항목별 집계 (공시 현금흐름표 초안)")
    for gname in ("DIR", "EXP", "REV", "WC", "INV_OUT", "INV_IN",
                  "FIN_OUT", "FIN_IN"):
        rows = lines(doc.get("allocations") or [], gname)
        if not rows:
            continue
        out.append("  [%s]" % GROUPS[gname][1])
        for tag, amt in rows:
            out.append("    %-38s %18s" % (tag[:38], f"{amt:,.0f}"))

    if res.warnings:
        out.append("")
        out.append("확인 필요 %d건" % len(res.warnings))
        for w in res.warnings[:40]:
            out.append("  %s" % w)
    if res.errors:
        out.append("")
        out.append("맞지 않는 것 %d건" % len(res.errors))
        for e in res.errors:
            out.append("  %s" % e)
    out.append("")
    out.append("판정: %s" % ("통과" if res.ok else "미완성. 위 항목을 해결한다"))
    if res.ok and not stats.get("class_checked"):
        # 통과는 산술(계정 항등식·현금 대사·손익 대사)이 닫혔다는 뜻이다. 분개장이 없으면 현금이
        # 어느 활동에서 나갔는지는 배분을 쓴 사람의 판단뿐이다. 통과 한 줄로 그것까지 믿게 하지 않는다
        out.append("  분류 미검증: 분개장(또는 현금 원장) 대사가 없다. 위 통과는 산술 통과다. 영업·투자·재무 "
                   "사이의 분류는 대사되지 않았으므로 배분 근거(원장·명세서)로 직접 확인한다")
    return "\n".join(out)


def main():
    if len(sys.argv) < 2:
        sys.stdout.write(__doc__)
        return 2
    path = sys.argv[1]
    if not os.path.exists(path):
        sys.stdout.write("파일이 없다: %s\n" % path)
        return 2
    try:
        doc = load(path)
    except ValueError as e:
        sys.stdout.write("JSON 을 읽지 못했다: %s\n" % e)
        return 2
    res, stats = verify(doc)
    if not stats:
        sys.stdout.write("\n".join(res.errors) + "\n")
        return 2
    sys.stdout.write(report(doc, res, stats) + "\n")
    return 0 if res.ok else 1


if __name__ == "__main__":
    sys.exit(main())
