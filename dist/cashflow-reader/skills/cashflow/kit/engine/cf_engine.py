# -*- coding: utf-8 -*-
"""현금흐름표 배분 엔진. 엑셀보다 먼저 파이썬이 숫자로 완성한다.

왜 엔진을 따로 두는가
    openpyxl 은 수식을 저장만 하고 계산하지 않는다. 엑셀에 수식만 써넣으면
    만든 사람이 결과를 볼 수 없고, 확인하려고 별도 시뮬레이터를 만들면 그것이
    빌더와 어긋나 거짓 PASS 를 낸다. 그래서 배분·검증을 여기서 숫자로 끝내고,
    엑셀은 그 결과를 수식과 함께 출력하는 역할만 한다.

배분 순서 (회계사가 실제로 하는 순서)
    1. 손익계산서의 비현금 손익을 상대 재무상태표 계정에 배정한다.
       감가상각비는 누계액에, 처분손익은 해당 자산에, 지분법손익은 투자주식에,
       환산손익은 외화 채권·채무에 붙는다.
    2. 명세서·원장에서 투자·재무 총액(취득·처분, 차입·상환)을 받는다.
    3. 비현금거래(미지급금 대체, 유동성 대체, 신규 리스)를 뺀다.
    4. 남은 것이 운전자본 증감이다. 이 잔여는 정당하다.
    5. 운전자본이 아닌 계정에 잔여가 남으면 미설명으로 표시한다. 근거 없이
       현금흐름 항목에 넣지 않는다.

핵심 규칙
    계정마다  E(차변측 증감) + Σ(배분액) = 0
    전체      영업 + 투자 + 재무 + 환율효과 = 현금및현금성자산 증감
"""
from collections import OrderedDict, defaultdict

from cf_common import norm_account

EPS = 0.5

# 현금흐름표에 들어가는 그룹과 그렇지 않은 그룹
CF_GROUPS = ("NI", "DIR", "REV", "EXP", "WC", "INV_OUT", "INV_IN",
             "FIN_OUT", "FIN_IN")
NONCF_GROUPS = ("MERGE", "ADJ", "NC_DR", "NC_CR")

# 잔여(plug)를 그대로 두어도 되는 그룹. 운전자본은 잔액 증감이 곧 조정액이다.
# 직접법 항목(이자·배당·법인세)은 정책이 켜져 있을 때만 허용한다. 미수수익처럼
# 주 태그가 '이자의 수취'인 계정은 잔여가 곧 현금 수취액이다.
PLUG_OK = ("WC",)
PLUG_OK_DIRECT = ("DIR",)


class Alloc(object):
    """배분 한 건. 근거가 없으면 만들지 않는다."""

    __slots__ = ("account", "group", "tag", "amount", "source", "basis")

    def __init__(self, account, group, tag, amount, source, basis):
        self.account = account
        self.group = group
        self.tag = tag
        self.amount = float(amount)
        self.source = source        # IS / 명세서 / 원장 / 키인 / 잔여
        self.basis = basis

    def as_dict(self):
        return {"account": self.account, "group": self.group, "tag": self.tag,
                "amount": self.amount, "source": self.source, "basis": self.basis}


class Engine(object):
    def __init__(self, builder):
        self.b = builder
        self.amap = builder.amap
        self.allocs = []
        self.notes = []
        self.by_account = defaultdict(list)
        self._acc = {norm_account(a["account"]): a for a in builder.accounts}

    # ------------------------------------------------------------ 기본
    def E(self, a):
        """차변측 증감. 자산은 당기-전기, 부채·자본은 전기-당기."""
        return (a["cur"] - a["pri"]) if a["side"] == "asset" \
            else (a["pri"] - a["cur"])

    def add(self, account, group, tag, amount, source, basis):
        if abs(amount) < EPS:
            return
        a = self._acc.get(norm_account(account))
        if a is None:
            self.notes.append("계정 없음: %s (%s %s)" % (account, group, tag))
            return
        al = Alloc(a["account"], group, tag, amount, source, basis)
        self.allocs.append(al)
        self.by_account[norm_account(a["account"])].append(al)

    def allocated(self, account):
        return sum(x.amount for x in self.by_account[norm_account(account)])

    def residual(self, a):
        """아직 설명되지 않은 금액. E + Σ배분 = 0 이 되려면 이만큼 더 필요하다."""
        return -self.E(a) - self.allocated(a["account"])

    # ------------------------------------------------------------ 1단계
    def step1_pl_to_bs(self, is_rows, pl_map):
        """손익계산서의 비현금 손익을 상대 재무상태표 계정에 배정한다.

        pl_map: [{"pl": "감가상각비", "group": "EXP", "sign": 1,
                  "bs": ["건물감가상각누계액", ...], "basis": "..."}]
        bs 가 여러 개면 각 계정의 잔여 범위 안에서 순서대로 채운다. 명세서가 있으면
        계정별 금액을 직접 주는 편이 정확하다.
        """
        used_pl = set()
        for m in pl_map:
            # 손익계산서 계정명은 태그와 정확히 같지 않다. `법인세비용(수익)` 처럼
            # 뒤에 붙거나 `감가상각비` 가 판관·제조로 나뉜다. 부분일치로 모은다.
            # 이자·배당은 직접법으로 별도 표시할 때만 비현금조정으로 부인한다.
            # 일반기업회계기준은 전부 영업활동이라 부인하지 않는다. 부인해 버리면
            # 그 금액만큼 가짜 운전자본 변동이 생긴다.
            if m.get("direct_only") and not self.b.direct_on:
                continue
            want = norm_account(m["pl"])
            # 접두 일치다. 부분일치로 하면 `감가상각비` 가 `유휴자산감가상각비` 까지
            # 먹어버린다. SUMIF 의 태그&"*" 와 같은 규칙으로 맞춘다.
            hits = [r for r in is_rows
                    if norm_account(r["account"]).startswith(want)
                    and norm_account(r["account"]) not in used_pl]
            if not hits:
                self.notes.append("손익계산서에 없음: %s" % m["pl"])
                continue
            for r in hits:
                used_pl.add(norm_account(r["account"]))
            amount = sum(r["cur"] for r in hits) * m.get("sign", 1)
            src_names = ", ".join(r["account"] for r in hits[:4])
            if abs(amount) < EPS:
                continue
            # 붙일 재무상태표 계정 후보.
            # 이름이 정확히 같은 계정을 먼저 본다. 부분일치만 쓰면 `차량운반구` 가
            # `차량운반구감가상각누계액` 까지 먹어서 유형자산처분이익이 누계액에
            # 붙는다. 총액 계정과 그 차감계정은 다른 계정이다.
            require = [norm_account(x) for x in (m.get("bs_require") or [])]
            targets = []
            for pat in (m.get("bs") or []):
                p = norm_account(pat)
                exact = [a for a in self.b.accounts
                         if not a.get("is_cash") and norm_account(a["account"]) == p]
                hits = exact or [a for a in self.b.accounts
                                 if not a.get("is_cash")
                                 and p in norm_account(a["account"])]
                for a in hits:
                    acc = norm_account(a["account"])
                    if require and not all(k in acc for k in require):
                        continue
                    if a not in targets:
                        targets.append(a)
            # 잔여가 곧 손익 계상액인 계정(대손충당금·평가충당금)은 4단계가 맡는다.
            # 여기서 먼저 붙이면 환입일 때 '유입없는수익' 으로 뒤집는 판정을 놓친다.
            deferred = [a for a in targets if (a.get("rule") or {}).get("plug_ok")]
            targets = [a for a in targets if a not in deferred]
            if not targets:
                if deferred:
                    continue          # 4단계에서 각 계정의 잔여로 잡힌다
                self.notes.append("%s %s 을 붙일 재무상태표 계정을 못 찾았다"
                                  % (m["pl"], f"{amount:,.0f}"))
                continue
            # 이미 명시 배분이 들어온 항목은 자동 배분하지 않는다. 명세서·원장에서
            # 계정별 금액을 받았다면 그것이 손익계산서 총액을 쪼갠 결과이므로,
            # 여기서 또 붙이면 이중계상이 된다.
            if any(x.group == m["group"] and x.source != "잔여"
                   for a in targets
                   for x in self.by_account[norm_account(a["account"])]):
                continue
            base = m.get("basis") or "손익계산서 %s" % m["pl"]
            if len(targets) == 1:
                self.add(targets[0]["account"], m["group"],
                         m.get("tag") or m["pl"], amount, "IS",
                         "%s (%s)" % (base, src_names))
                continue

            # 대상이 여럿이면 어느 계정에 얼마인지는 손익계산서로 알 수 없다.
            # 잔여 여력을 보고 순서대로 채우면, 처분이익이 마침 잔여가 남은
            # 엉뚱한 자산에 꽂힌다. 그래서 사전이 명시로 허용한 경우에만
            # 각 계정의 잔여를 '전액' 가져가고, 합계가 손익계산서 금액과
            # 맞지 않으면 배분하지 않는다.
            if m.get("spread") != "residual":
                self.notes.append(
                    "%s %s 은 대상 계정이 %d개다. 계정별 금액을 명시 배분으로 "
                    "줘야 한다 (%s). 잔여로 나눠 붙이면 엉뚱한 자산에 꽂힌다"
                    % (m["pl"], f"{amount:,.0f}", len(targets),
                       ", ".join(a["account"] for a in targets[:5])))
                continue
            takes = [(a, self.residual(a)) for a in targets]
            takes = [(a, v) for a, v in takes
                     if abs(v) > EPS and (v > 0) == (amount > 0)]
            tot = sum(v for _, v in takes)
            if abs(tot - amount) > EPS:
                self.notes.append(
                    "%s %s 과 대상 계정 잔여 합계 %s 가 %s 만큼 다르다. "
                    "처분자산 누계액 제거 같은 비현금 항목을 명시 배분으로 "
                    "먼저 넣어야 한다. 차이를 잔여로 흡수하지 않았다"
                    % (m["pl"], f"{amount:,.0f}", f"{tot:,.0f}",
                       f"{tot - amount:,.0f}"))
                continue
            for a, v in takes:
                self.add(a["account"], m["group"], m.get("tag") or m["pl"], v,
                         "IS", "%s (%s) 중 %s 귀속분. 이 계정의 잔여 전액"
                         % (base, src_names, a["account"]))

    # ------------------------------------------------------------ 2·3단계
    def step2_explicit(self, entries):
        """명세서·원장·키인에서 온 배분. 근거 문자열이 없으면 받지 않는다."""
        for it in entries:
            if not it.get("basis"):
                self.notes.append("근거 없음: %s / %s" % (it.get("account"),
                                                        it.get("tag")))
                continue
            self.add(it["account"], it["group"], it.get("tag"),
                     it["amount"], it.get("source", "키인"), it["basis"])

    # ------------------------------------------------------------ 4·5단계
    def step4_working_capital(self):
        """남은 것을 운전자본으로 돌린다. 잔여가 정당한 계정만 받는다.

        잔여를 받아도 되는 경우는 셋뿐이다.
            운전자본(WC)      잔액 증감이 곧 조정액이다
            직접법(DIR)       미수수익처럼 잔여가 곧 현금 수취·지급액이다
            사전이 허용한 것  대손충당금·평가충당금처럼 잔여가 곧 손익 계상액이다
                              (account_map 의 rule 에 plug_ok 로 적는다)
        그 밖에는 미설명으로 이름을 찍는다. 방향만 보고 취득·처분에 꽂으면
        상각 때문에 줄어든 무형자산이 '처분'으로 잡히는 식으로 현금흐름표가
        거짓으로 완성된다.
        """
        self.unexplained = []
        for a in self.b.accounts:
            if a.get("is_cash"):
                continue
            resid = self.residual(a)
            if abs(resid) < EPS:
                continue
            rule = a.get("rule") or {}
            g = rule.get("primary", {}).get("g")
            tag = rule.get("primary", {}).get("t")
            if g == "DIR" and not self.b.direct_on:
                g = "WC"
                tag = None
            # 투자·재무·비현금 그룹은 여기 해당하지 않으므로, 취득·처분·차입·상환에
            # 잔여가 꽂히는 일은 애초에 생기지 않는다. 감가상각누계액처럼 주 태그가
            # EXP 인 계정도 plug_ok 가 없으면 걸러진다. 총괄표 대상인지는 따로 보지
            # 않는다. 확정급여채무·사외적립자산처럼 총괄표를 쓰면서도 잔여가 곧
            # 영업활동 현금흐름인 계정이 있다.
            ok = (g in PLUG_OK) or (g in PLUG_OK_DIRECT and self.b.direct_on) \
                or bool(rule.get("plug_ok"))
            # 근거가 하나도 없는 기본값(사전에도 없고 이름 신호도 없는 계정)과 현금 여부를 묻는
            # 예금성 계정은 잔여를 받지 않는다. '기타유동자산의 감소(증가)'로 조용히 닫으면 예금
            # 감소가 영업활동이 되고 현금 증감은 0 으로 맞아 검증을 통과한다.
            reason = ""
            if a.get("cash_question"):
                ok = False
                reason = ("예금성 이름인데 현금 목록에도 제외 목록에도 없다. 현금및현금성자산이면 cf_map.json "
                          "의 cash_accounts 에 이름을 적고, 금융상품이면 cf_alloc.json 에 투자활동 배분을 적는다")
            elif rule.get("fallback_default"):
                ok = False
                reason = ("사전에 없고 이름 신호도 없는 계정이다. 운전자본이면 cf_alloc.json 에 WC 배분을, "
                          "아니면 해당 활동의 배분을 근거와 함께 적는다")
            if ok:
                g, tag = self._flip_sign_group(rule, g, tag, resid)
                self.add(a["account"], g, tag, resid, "잔여",
                         "잔액 증감에서 위 항목을 뺀 나머지")
            else:
                self.unexplained.append({"account": a["account"], "amount": resid,
                                         "group": g, "tag": tag, "reason": reason,
                                         "rf_group": self.b._rf_group(a)})

    @staticmethod
    def _flip_sign_group(rule, g, tag, amount):
        """환입·환입성 잔여는 '유출없는비용'이 아니라 '유입없는수익'에 놓는다.

        평가충당금이 줄면 평가손실환입이다. 이걸 비용 가산 열에 음수로 두면
        공시 현금흐름표의 조정 항목에 `재고자산평가손실 (1,000,000)` 처럼
        음수 비용이 찍힌다. 금액은 같아도 표시가 틀린다.
        """
        pair = {"EXP": "REV", "REV": "EXP"}
        if g not in pair:
            return g, tag
        wrong = (g == "EXP" and amount < 0) or (g == "REV" and amount > 0)
        if not wrong:
            return g, tag
        mate = pair[g]
        alt = next((x for x in (rule.get("also") or [])
                    if x.get("g") == mate and x.get("t")), None)
        return mate, (alt["t"] if alt else tag)

    # ------------------------------------------------------------ 집계
    def totals(self):
        g = defaultdict(float)
        for x in self.allocs:
            g[x.group] += x.amount
        op = sum(g[k] for k in ("NI", "DIR", "REV", "EXP", "WC"))
        inv = g["INV_OUT"] + g["INV_IN"]
        fin = g["FIN_OUT"] + g["FIN_IN"]
        # 현금및현금성자산의 환율변동효과. 제1007호 28 은 이것을 세 활동과
        # **구분해** 표시하라고 한다. 구분해 표시하는 것이지 빼는 것이 아니다 —
        # 현금 증감은 세 활동에 이 효과까지 더해야 맞는다.
        # 이 항을 대사에서 빼 두면 외화현금을 가진 회사는 3활동을 정확히
        # 맞추고도 환율변동효과만큼 차이가 나 계속 FAIL 한다.
        fx = g["FX"]
        noncf = sum(g[k] for k in NONCF_GROUPS)
        cash = sum(a["cur"] - a["pri"] for a in self.b.accounts if a.get("is_cash"))
        unexp = sum(x["amount"] for x in getattr(self, "unexplained", []))
        return {"groups": dict(g), "영업": op, "투자": inv, "재무": fin,
                "환율효과": fx, "비현금": noncf, "현금증감": cash,
                "3활동": op + inv + fin, "미설명": unexp,
                "차이": op + inv + fin + fx - cash}

    def account_checks(self):
        """계정별 E + Σ배분 = 0. 0 이 아닌 것만 돌려준다."""
        out = []
        for a in self.b.accounts:
            if a.get("is_cash"):
                continue
            r = self.residual(a)
            if abs(r) > EPS:
                out.append({"account": a["account"], "E": self.E(a),
                            "allocated": self.allocated(a["account"]),
                            "residual": r})
        return out

    def lines(self, group):
        """표시항목별 집계. 공시 현금흐름표가 이걸 그대로 쓴다."""
        d = defaultdict(float)
        for x in self.allocs:
            if x.group == group and x.tag:
                d[x.tag] += x.amount
        ref = self.amap["tag_dictionary"].get(group) or []
        idx = {t: i for i, t in enumerate(ref)}
        return sorted(d.items(), key=lambda t: (idx.get(t[0], 9999), t[0]))

    def report(self):
        t = self.totals()
        out = []
        out.append("영업활동      %18s" % f"{t['영업']:,.0f}")
        out.append("투자활동      %18s" % f"{t['투자']:,.0f}")
        out.append("재무활동      %18s" % f"{t['재무']:,.0f}")
        out.append("-" * 34)
        out.append("3활동 합계    %18s" % f"{t['3활동']:,.0f}")
        out.append("현금 증감     %18s" % f"{t['현금증감']:,.0f}")
        out.append("차이          %18s  %s"
                   % (f"{t['차이']:,.0f}",
                      "PASS" if abs(t["차이"]) < EPS else "FAIL"))
        if getattr(self, "unexplained", None):
            out.append("")
            out.append("미설명 잔액 %d건 (근거 없이 현금흐름 항목에 넣지 않았다)"
                       % len(self.unexplained))
            for x in sorted(self.unexplained,
                            key=lambda z: -abs(z["amount"]))[:20]:
                out.append("  %-28s %16s   %s"
                           % (x["account"][:28], f"{x['amount']:,.0f}",
                              x["rf_group"] or ""))
        # 근거 없이 넣지 않은 것 가운데 사람이 답해야 닫히는 것. 20건에서 자르지 않고 전부 찍는다
        ask = [x for x in (getattr(self, "unexplained", None) or []) if x.get("reason")]
        if ask:
            out.append("")
            out.append("자동으로 넣지 않은 계정 %d건 (답을 받아야 닫힌다)" % len(ask))
            for x in sorted(ask, key=lambda z: -abs(z["amount"])):
                out.append("  %-28s %16s   %s"
                           % (x["account"][:28], f"{x['amount']:,.0f}", x["reason"]))
        # 사전에 없어 이름으로 추정해 잔여를 받은 계정. 건수만 찍으면 무엇이 추정인지 모른다
        est = []
        for a in self.b.accounts:
            rule = a.get("rule") or {}
            if not rule.get("fallback") or a.get("is_cash"):
                continue
            for x in self.by_account[norm_account(a["account"])]:
                if x.source == "잔여":
                    est.append((a["account"], x.amount, x.tag or ""))
        if est:
            out.append("")
            out.append("추정 분류로 잔여를 넣은 계정 %d건 (사전에 없는 계정. 이름으로 추정했다. "
                       "다르면 cf_alloc.json 에 배분을 적는다)" % len(est))
            for acc, amt, tag in sorted(est, key=lambda z: -abs(z[1])):
                out.append("  %-28s %16s   %s" % (acc[:28], f"{amt:,.0f}", tag))
        if self.notes:
            out.append("")
            out.append("확인 필요")
            for n in self.notes[:20]:
                out.append("  %s" % n)
        return "\n".join(out)
