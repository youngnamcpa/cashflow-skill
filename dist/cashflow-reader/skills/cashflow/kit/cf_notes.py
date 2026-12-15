# -*- coding: utf-8 -*-
"""현금흐름표 주석 초안 — 작성 기준에 맞춰 만든다.

'CF주석 검토' 시트는 정산표 열을 수식으로 물고 있는 검토용 시트라 기준을 가리지 않는다.
이 모듈은 cf_work.json 의 배분만으로 기준별 주석 초안을 따로 만든다.

    --basis kifrs      'CF주석_종전'   제1001호와 개정 전 제1007호
    --basis kifrs1118  'CF주석_1118'   제1118호와 그에 따라 개정된 제1007호
    --basis kgaap      만들지 않는다 (일반기업회계기준은 'CF주석 검토' 를 쓴다)

담는 것
    (0) 작성 기준과 활동 분류 정책
        종전: 이자·배당·법인세 분류는 회사가 고른 정책 (개정 전 제1007호 문단 31~36)
        제1118호: 간접법은 영업손익에서 출발, 이자 지급·배당금 지급 재무, 이자·배당금
                  수취 투자 (개정 제1007호. 개정 문단 번호 확인 필요), 법인세 영업
                  (제1007호 문단 35). 주된 사업활동 예외 기업(자산 투자·고객 금융 제공이
                  주된 사업활동)은 이 스킬이 자동으로 분류하지 않는다
        기간과 기준이 맞는지도 본다 (제1118호 문단 C1·C2)
    (1) 영업에서 창출된 현금. 종전은 당기순이익, 제1118호는 영업이익에서 출발
    (2) 현금의 유입·유출이 없는 투자·재무 거래 (문단 43·44). 거래마다 한 줄,
        평가·재측정·장부액 제거처럼 문단 43 대상이 아닌 것은 '제외 후보' 로 표시
    (3) 재무활동에서 생기는 부채의 변동 (문단 44A~44E). 이자 지급이 재무활동이면
        (제1118호, 또는 종전 기준에서 그렇게 고른 회사) 미지급이자도 표에 넣는다
    (4) 현금및현금성자산의 구성 (문단 45)
    (5) 공급자금융약정 (문단 44F~44H). 원장에서 알 수 없어 inputs 로만 받는다
    (6) 리스의 총 현금유출 (제1116호 문단 53⑺)

숫자는 값으로 쓰고, 표 안의 합계와 '차이 (0 이어야 함)' 는 수식이다. 공시용 시트와의
대사도 수식이라 엑셀에서 다시 계산해도 맞아야 한다. 주석 문구와 공시 여부는 회계사가 정한다.
"""
from __future__ import unicode_literals

import re
from collections import OrderedDict

import os as _os
import sys as _sys
_ENG = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), "engine")
if _ENG not in _sys.path:
    _sys.path.insert(0, _ENG)
from cf_common import WC_LINE  # noqa: E402  본문·제1118호 표와 같은 운전자본 소계 줄 이름

#: 원문으로 확인하지 못한 개정 문단은 번호를 적지 않는다
UNVERIFIED_PARA = "개정 문단 번호 확인 필요"
EPS = 0.5
SHEET = {"kifrs": "CF주석_종전", "kifrs1118": "CF주석_1118"}
START_1118 = "2027-01-01"
INT_WORDS = ("이자",)


def norm(v):
    return "".join(str(v or "").split())


def _styler():
    try:
        from cf_common import style_cell, COLOR, NUMFMT
    except Exception:
        import cf_1118
        return cf_1118._styler()
    return style_cell, COLOR, NUMFMT


def dir_key(label):
    t = norm(label)
    if "법인세" in t:
        return "tax"
    if "이자" in t:
        return "int_out" if "지급" in t else "int_in"
    if "배당" in t:
        return "div_out" if "지급" in t else "div_in"
    return None


def is_fx(tag):
    t = norm(tag)
    return "외화환산" in t or "외환" in t


def _policy(inputs):
    return (inputs or {}).get("회계정책") or {}


def _interest_paid_is_financing(basis, inputs):
    if basis == "kifrs1118":
        return True
    return "재무" in str(_policy(inputs).get("이자의 지급", ""))


def _period_start(meta):
    """기간 시작일. meta.cur_start 가 없으면 전기말 다음 날로 본다."""
    s = (meta or {}).get("cur_start")
    if s:
        return str(s)[:10]
    pe = str((meta or {}).get("pri_end") or "")[:10]
    if len(pe) == 10 and pe[5:] == "12-31":
        return "%04d-01-01" % (int(pe[:4]) + 1)
    return None


# ------------------------------------------------------------------ 계산
def compute(doc, basis, conv=None):
    """시트에 쓸 숫자를 모은다. 시트 없이 테스트할 수 있게 따로 둔다."""
    allocs = doc.get("allocations") or []
    accounts = doc.get("accounts") or []
    inputs = doc.get("inputs") or {}
    meta = doc.get("meta") or {}
    acc = dict((a["account"], a) for a in accounts)
    side = dict((a["account"], a.get("side")) for a in accounts)
    checks = []

    # (0) 기준과 기간
    start = _period_start(meta)
    period_note = None
    if basis == "kifrs1118" and start and start < START_1118:
        period_note = ("기간 시작일 %s 은 제1118호 시행일(2027-01-01 이후 시작 회계연도) 전이다. "
                       "공시용으로 쓰면 조기 적용이므로 그 사실을 공시한다(제1118호 문단 C1). "
                       "2027년 재무제표의 비교기간으로 재작성한 것이면 비교 열 금액으로 쓴다(문단 C2)." % start)
    if basis == "kifrs" and start and start >= START_1118:
        period_note = ("기간 시작일 %s 은 제1118호 시행 후다. 종전 기준으로 작성할 근거를 확인한다"
                       "(제1118호 문단 C1)." % start)
        checks.append(period_note)
    if basis == "kifrs1118" and _policy(inputs).get("주된사업활동"):
        checks.append("inputs.회계정책.주된사업활동 이 있다. 자산 투자나 고객 금융 제공이 주된 사업활동이면 "
                      "이자·배당 분류는 손익계산서 범주를 따른다(개정 제1007호. %s). "
                      "이 스킬의 자동 분류를 그대로 쓰지 않는다" % UNVERIFIED_PARA)

    # (1) 영업에서 창출된 현금
    wc = OrderedDict()
    for x in allocs:
        if x.get("group") == "WC":
            _wkey = x.get("tag") or ("%s의 증감" % x["account"])
            wc[_wkey] = wc.get(_wkey, 0.0) + float(x.get("amount") or 0)
    if basis == "kifrs1118":
        if conv is None:
            import cf_1118
            conv = cf_1118.convert(doc)
        start_label, start_amt = "영업이익", conv["o_used"]
        adj = OrderedDict((t, v) for t, v in conv["kept"].items() if abs(v) > EPS)
        bridge = [("당기순이익", conv["ni"])] + [
            ("%s [%s 범주]" % (i["tag"], i["category"]), -i["amount"]) for i in conv["n_items"]]
    else:
        ni = sum(float(x.get("amount") or 0) for x in allocs if x.get("group") == "NI")
        if not any(x.get("group") == "NI" for x in allocs):
            ni = float(meta.get("net_income") or 0)
        start_label, start_amt = "당기순이익", ni
        adj = OrderedDict()
        for x in allocs:
            if x.get("group") in ("REV", "EXP"):
                t = x.get("tag") or "(태그 없음)"
                adj[t] = adj.get(t, 0.0) + float(x.get("amount") or 0)
        adj = OrderedDict((t, v) for t, v in adj.items() if abs(v) > EPS)
        bridge = []
    generated = start_amt + sum(adj.values()) + sum(wc.values())

    # (2) 비현금거래. 같은 태그의 차변·대변 짝을 한 줄로. 짝이 다른 태그에 있으면 '짝 확인'
    nc = OrderedDict()
    for x in allocs:
        if x.get("group") not in ("NC_DR", "NC_CR"):
            continue
        t = x.get("tag") or "(태그 없음)"
        e = nc.setdefault(t, {"dr": 0.0, "cr": 0.0, "accounts": []})
        e["dr" if x["group"] == "NC_DR" else "cr"] += float(x.get("amount") or 0)
        if x["account"] not in e["accounts"]:
            e["accounts"].append(x["account"])
    nc_rows = []
    for t, e in nc.items():
        amount = max(abs(e["dr"]), abs(e["cr"]))
        eq = [a for a in e["accounts"] if side.get(a) == "equity"]
        accum = [a for a in e["accounts"] if "누계액" in a]
        if eq:
            verdict, why = "제외 후보", "자본(기타포괄손익 등) 상대 계정 %s. 평가·재측정은 문단 43 의 투자·재무 거래가 아니다" % ", ".join(eq)
        elif accum:
            verdict, why = "제외 후보", "처분·폐기 장부액 제거 (%s). 처분 현금은 투자활동에 이미 있다" % ", ".join(accum)
        elif abs(e["dr"] + e["cr"]) > EPS:
            verdict = "짝 확인"
            why = ("차변 %s / 대변 %s. 상대편이 다른 태그에 있거나 일부가 다른 거래다. 같은 거래의 태그를 "
                   "하나로 맞추면 한 줄이 된다 (계정 %s)" % (_f(e["dr"]), _f(e["cr"]), " / ".join(e["accounts"])))
        else:
            verdict, why = "주석 후보", "상대 계정 %s" % " / ".join(e["accounts"])
        nc_rows.append({"tag": t, "amount": amount, "verdict": verdict, "why": why})
    n_pair = sum(1 for x in nc_rows if x["verdict"] == "짝 확인")
    if n_pair:
        checks.append("비현금거래 %d건은 차변·대변이 같은 태그에 짝지어 있지 않다('짝 확인'). 주석 후보 합계에서 "
                      "뺐다. 같은 거래면 태그를 맞추고, 아니면 각각 판단한다" % n_pair)

    # (3) 재무활동 부채 변동
    fin_cf_int = _interest_paid_is_financing(basis, inputs)
    mixed_int = [m for m in inputs.get("활동혼합계정") or []
                 if "이자" in str(m.get("성격", "")) and side.get(m.get("account")) == "liability"]
    mixed_names = set(m["account"] for m in mixed_int)

    def is_int_paid(x):
        return dir_key(x.get("tag")) == "int_out" and x.get("group") in ("DIR", "FIN_OUT")

    def int_part(name):
        return [x for x in allocs if x["account"] == name and
                (is_int_paid(x) or
                 (x.get("group") in ("REV", "EXP") and any(w in norm(x.get("tag")) for w in INT_WORDS)))]

    fin_accounts = []
    for a in accounts:
        if a.get("side") != "liability" or a["account"] in mixed_names:
            continue
        groups = set(x.get("group") for x in allocs if x["account"] == a["account"] and not is_int_paid(x))
        if groups & {"FIN_IN", "FIN_OUT"}:
            fin_accounts.append(a["account"])
    # 제1007호 문단 44C: 미래에 재무활동으로 분류될 현금흐름과 관련된 부채도 대상이다. 당기에 현금이
    # 안 오가고 유동성 대체·신규 리스만 있은 장기차입금·리스부채(비유동)를 빼면 표가 반쪽이 된다.
    # ① 재무활동 부채와 같은 비현금 태그로 짝지어진 부채 ② 이름이 차입금·사채·리스부채인 부채를 더한다
    liab = [a for a in accounts if a.get("side") == "liability" and a["account"] not in mixed_names]
    grow = True
    while grow:
        grow = False
        # 범용 태그(기타 대체 등)로 영업 부채가 딸려 오지 않게 차입·리스·유동성 성격 태그만 잇는다
        nc_tags = set(norm(x.get("tag")) for x in allocs
                      if x["account"] in fin_accounts and str(x.get("group", "")).startswith("NC")
                      and re.search(r"유동성|리스|차입|사채", norm(x.get("tag"))))
        for a in liab:
            if a["account"] in fin_accounts:
                continue
            mine = [x for x in allocs if x["account"] == a["account"]]
            nm = norm(a["account"])
            # 비현금 짝으로 이어도 차입·사채·리스부채 성격 이름만 받는다. 복구충당부채(사용권자산과 같은
            # 태그로 인식)·장기미지급금(범용 「유동성 대체」 태그) 같은 영업 부채가 딸려 오지 않게 한다
            fin_like = re.search(r"차입|사채|리스부채|유동성장기부채|장기부채", nm) and \
                not re.search(r"충당|미지급|선수|예수|퇴직|이연|보증금", nm)
            linked = fin_like and any(str(x.get("group", "")).startswith("NC") and norm(x.get("tag")) in nc_tags
                                      for x in mine)
            named = re.search(r"차입금|사채|리스부채", norm(a["account"])) and "이자" not in norm(a["account"]) \
                and (abs(float(a.get("pri") or 0)) > EPS or abs(float(a.get("cur") or 0)) > EPS)
            if linked or named:
                fin_accounts.append(a["account"])
                grow = True
    rows44 = []
    for name in fin_accounts:
        rows44.append(_row44(name, acc[name]["pri"], acc[name]["cur"],
                             [x for x in allocs if x["account"] == name], fin_cf_int))
    covered = set(fin_accounts)
    accrued = None
    if fin_cf_int:
        # 미지급이자. 혼합계정의 이자성 잔액이 있으면 그것으로, 없으면 기초·기말 0 으로 세운다
        none_ok = dict((m.get("account"), m) for m in inputs.get("활동혼합계정") or [] if m.get("해당없음"))
        names = [m["account"] for m in mixed_int]
        for x in allocs:
            if is_int_paid(x) and x["account"] not in covered and x["account"] not in names:
                names.append(x["account"])
        for name in names:
            m = next((mm for mm in mixed_int if mm["account"] == name), None)
            if m is not None:
                row = _row44("미지급이자 (%s 중 이자성)" % name, float(m.get("전기말_비영업") or 0),
                             float(m.get("당기말_비영업") or 0), int_part(name), True)
                row["basis"] = "inputs.활동혼합계정 %s (%s)" % (name, m.get("근거", ""))
            else:
                row = _row44("미지급이자 (%s 중 이자성)" % name, 0.0, 0.0, int_part(name), True)
                if name in none_ok:
                    row["basis"] = "기초·기말 0. inputs.활동혼합계정 %s 해당없음 (%s)" % (
                        name, none_ok[name].get("근거", ""))
                else:
                    row["basis"] = "기초·기말 0 으로 두었다. 미지급이자 잔액을 받지 않았다"
                    checks.append("%s 에서 이자를 지급했는데 미지급이자 잔액(inputs.활동혼합계정 의 이자성 "
                                  "부채)이 없다. 잔액이 있으면 넣는다(제1007호 문단 44C)" % name)
            rows44.append(row)
            covered.add(name)
            accrued = accrued or row
    # 표 밖의 재무활동 현금흐름 (자본 거래, 배당금 지급 등). 본문 대사에 더한다
    fin_other = OrderedDict()
    for x in allocs:
        if x["account"] in covered:
            continue
        g = x.get("group")
        k = dir_key(x.get("tag"))
        if g in ("FIN_IN", "FIN_OUT") or (basis == "kifrs1118" and g == "DIR" and k in ("int_out", "div_out")):
            t = x.get("tag") or x["account"]
            fin_other[t] = fin_other.get(t, 0.0) + float(x.get("amount") or 0)
    pl_int = sum(float(p.get("amount") or 0) for p in doc.get("pl") or []
                 if norm(p.get("tag")) == "이자비용")
    int_in_table = sum(r["interest"] for r in rows44)

    # (4) 현금 구성
    cash = [(a["account"], float(a["pri"]), float(a["cur"])) for a in accounts if a.get("is_cash")]

    # (5) 공급자금융약정
    sfa = inputs.get("공급자금융약정")
    if isinstance(sfa, dict):
        sfa = OrderedDict((k, v) for k, v in sfa.items() if not str(k).startswith("_"))
        if all(v in (None, "") for k, v in sfa.items() if k != "근거"):
            sfa = None                      # 템플릿을 채우지 않은 채로 넘어왔다
    if sfa is None:
        checks.append("공급자금융약정(역팩토링 등) 해당 여부를 받지 않았다. 있으면 inputs.공급자금융약정 에 "
                      "조건, 기초·기말 장부금액, 공급자가 이미 받은 금액, 지급기일 범위, 비현금 변동을 넣는다"
                      "(제1007호 문단 44F~44H)")

    # (6) 리스 총 현금유출
    lease_acc = [a["account"] for a in accounts if "리스부채" in norm(a["account"])]
    lease_principal = -sum(float(x.get("amount") or 0) for x in allocs
                           if x["account"] in lease_acc and x.get("group") == "FIN_OUT"
                           and dir_key(x.get("tag")) != "int_out")
    lease_interest = -sum(float(x.get("amount") or 0) for x in allocs
                          if x["account"] in lease_acc and dir_key(x.get("tag")) == "int_out"
                          and x.get("group") in ("DIR", "FIN_OUT"))
    short = (inputs.get("단기소액리스료") if isinstance(inputs.get("단기소액리스료"), (int, float)) else None)

    return {"basis": basis, "start": start, "cur_end": (str(meta.get("cur_end") or "")[:10] or None), "period_note": period_note, "policy": _policy(inputs),
            "start_label": start_label, "start_amt": start_amt, "adj": adj, "wc": wc,
            "generated": generated, "bridge": bridge, "nc": nc_rows, "rows44": rows44,
            "fin_cf_int": fin_cf_int, "pl_int": pl_int, "int_in_table": int_in_table,
            "accrued": accrued, "fin_other": fin_other, "cash": cash, "sfa": sfa, "lease_principal": lease_principal,
            "lease_interest": lease_interest, "lease_short": short, "checks": checks,
            "conv": conv}


def _row44(name, pri, cur, allocs, fin_cf_int):
    cols = OrderedDict((k, 0.0) for k in ("cash", "new_lease", "current", "fx", "interest", "other"))
    for x in allocs:
        v = float(x.get("amount") or 0)
        g, tag = x.get("group"), norm(x.get("tag"))
        if g in ("FIN_IN", "FIN_OUT"):
            cols["cash"] += v
        elif g == "DIR" and dir_key(tag) in ("int_out", "div_out"):
            cols["cash" if fin_cf_int else "other"] += v
        elif g in ("NC_DR", "NC_CR") and (("리스" in tag and any(w in tag for w in ("신규", "인식", "취득", "체결", "증가", "사용권"))) or ("사용권" in tag and "유동성" not in tag)):
            cols["new_lease"] += v
        elif g in ("NC_DR", "NC_CR") and "유동성" in tag:
            cols["current"] += v
        elif g in ("REV", "EXP") and is_fx(tag):
            cols["fx"] += v
        elif g in ("REV", "EXP") and any(w in tag for w in INT_WORDS):
            cols["interest"] += v
        else:
            cols["other"] += v
    d = dict(cols)
    d.update({"name": name, "pri": float(pri), "cur": float(cur), "basis": ""})
    return d


def _f(v):
    return "{:,.0f}".format(float(v))


# ------------------------------------------------------------------ 시트
def _find_row(ws, pred, col=2):
    for r in range(1, ws.max_row + 1):
        v = norm(ws.cell(r, col).value)
        if v and pred(v):
            return r
    return None


def write_sheet(wb, c, entity="", after=None):
    style_cell, COLOR, NUMFMT = _styler()
    name = SHEET[c["basis"]]
    if name in wb.sheetnames:
        del wb[name]
    idx = (wb.sheetnames.index(after) + 1) if after and after in wb.sheetnames else None
    ws = wb.create_sheet(name, idx)
    ws.sheet_view.showGridLines = False
    calc, chk, rev = COLOR["calc"], COLOR["check"], COLOR.get("review", "FFEB9C")
    keyin = COLOR.get("keyin", "FFF2CC")
    r = [1]

    def st(row, col, v, bold=False, num=False, fill=None, border=True, wrap=False, fg=None):
        cell = ws.cell(row, col, v)
        style_cell(cell, bold=bold, numfmt=(NUMFMT if num else None), fill=fill, fg=fg,
                   border=border, wrap=wrap, align=("right" if num else None))
        return cell

    def head(cols):
        for i, v in enumerate(cols):
            style_cell(ws.cell(r[0], 2 + i, v), bold=True, fill=COLOR["header_bg"],
                       fg=COLOR["header_fg"], align="center", wrap=True, border=True)
        r[0] += 1

    def text(v, bold=False, fill=None):
        st(r[0], 2, v, bold=bold, border=False, fill=fill)
        r[0] += 1

    def line(label, cur, basis="", bold=False, fill=None, prior=True):
        row = r[0]
        st(row, 2, label, bold=bold, fill=fill)
        st(row, 3, cur, num=True, bold=bold, fill=fill)
        st(row, 4, None, num=True, fill=keyin if prior else fill)
        st(row, 5, basis, fill=fill if fill in (chk, rev) else None, wrap=False)
        r[0] += 1
        return row

    is18 = c["basis"] == "kifrs1118"
    title = "현금흐름표 주석 초안 (%s)" % ("제1118호 기준" if is18 else "종전 기준")
    text(title, bold=True)
    text(entity)
    if c.get("start") or c.get("cur_end"):
        text("당기 %s ~ %s" % (c.get("start") or "(시작일 미입력)", c.get("cur_end") or "(종료일 미입력)"))
    text("(단위 : 원)  전기 열은 키인. %s" % (
        "제1118호로 재작성한 비교기간 금액(제1118호 문단 C2). 반기면 전년 동기 누적기간(제1034호 문단 20⑷)"
        if is18 else "전기 공시 금액. 반기면 전년 동기 누적기간(제1034호 문단 20⑷)"))
    r[0] += 1

    # (0)
    text("(0) 작성 기준과 활동 분류", bold=True)
    pol = c["policy"]
    if is18:
        lines = ["간접법으로 영업활동현금흐름을 표시하며 영업손익에서 출발함 (개정 제1007호. %s)" % UNVERIFIED_PARA,
                 "이자의 지급과 배당금의 지급은 재무활동, 이자와 배당금의 수취는 투자활동으로 분류함 "
                 "(개정 제1007호. %s). 자산 투자나 고객 금융 제공이 주된 사업활동인 기업은 "
                 "개정 제1007호의 해당 예외 문단을 따로 적용함" % UNVERIFIED_PARA,
                 "법인세의 납부는 영업활동으로 분류함 (제1007호 문단 35)"]
    else:
        lines = ["간접법으로 영업활동현금흐름을 표시하며 당기순손익에서 출발함 (제1007호 문단 18⑵·20)",
                 "이자의 수취 %s, 이자의 지급 %s, 배당금의 수취 %s, 배당금의 지급 %s, 법인세의 납부 %s "
                 "활동으로 분류함. 회사가 고른 정책이며 매 기간 일관되게 적용함 (개정 전 제1007호 문단 31~36)"
                 % tuple(pol.get(k, "(미입력)") for k in ("이자의 수취", "이자의 지급", "배당금의 수취",
                                                          "배당금의 지급", "법인세의 납부"))]
    for x in lines:
        text("  " + x)
    if c["period_note"]:
        text("  " + c["period_note"], fill=rev)
    r[0] += 1

    # (1)
    text("(1) 영업에서 창출된 현금", bold=True)
    head(["항목", "당기", "전기", "근거"])
    st0 = line(c["start_label"], c["start_amt"], "공시용 현금흐름표의 출발점")
    a0 = r[0]
    st(r[0], 2, "%s 조정을 위한 가감" % c["start_label"], bold=True)
    adj_head = r[0]
    r[0] += 1
    first = r[0]
    for t, v in c["adj"].items():
        line("  " + t, v, "영업 범주 손익조정" if is18 else "당기순이익 조정")
    st(adj_head, 3, ("=SUM(C%d:C%d)" % (first, r[0] - 1)) if r[0] > first else 0, num=True, bold=True)
    st(adj_head, 4, None, num=True, fill=keyin)
    w_head = r[0]
    st(r[0], 2, WC_LINE, bold=True)
    r[0] += 1
    first = r[0]
    for a, v in c["wc"].items():
        if abs(v) > EPS:
            _wlbl = a if (any(a.endswith(s) for s in ("증감", "지급", "감소", "증가", "수취", "납부", "상환")) or "의 " in a) else ("%s의 증감" % a)
            line("  " + _wlbl, v, "운전자본")
    st(w_head, 3, ("=SUM(C%d:C%d)" % (first, r[0] - 1)) if r[0] > first else 0, num=True, bold=True)
    st(w_head, 4, None, num=True, fill=keyin)
    tot = line("영업에서 창출된 현금", "=C%d+C%d+C%d" % (st0, adj_head, w_head), "", True, calc)
    disc = ("공시용(CF)_1118" if is18 else "공시용(CF)")
    ref = None
    if disc in wb.sheetnames:
        d = wb[disc]
        if is18:
            rr = _find_row(d, lambda v: v == "영업에서창출된현금")
            ref = ("'%s'!C%d" % (disc, rr)) if rr else None
        else:
            rows = [_find_row(d, lambda v: v.startswith("당기순이익")),
                    _find_row(d, lambda v: v.startswith("당기순이익조정")),
                    _find_row(d, lambda v: v.startswith("영업활동으로인한자산"))]
            if all(rows):
                ref = "(%s)" % "+".join("'%s'!C%d" % (disc, x) for x in rows)
    if ref:
        line("차이 (0 이어야 함) 위 합계 - %s" % disc, "=C%d-%s" % (tot, ref), "본문과 대사", True, chk, prior=False)
    else:
        line("차이 (0 이어야 함) 위 합계 - 산출값", "=C%d-%s" % (tot, round(c["generated"], 2)),
             "공시용 시트에서 대사할 줄을 못 찾았다", True, chk, prior=False)
    if is18 and c["bridge"]:
        r[0] += 1
        if c.get("period_note") and "조기 적용" in c["period_note"]:
            text("  [공시 문안 초안 · 제1118호 문단 C1·C2] 회사는 기업회계기준서 제1118호 '재무제표의 표시와 공시'를 조기 적용하였으며, 개정 제1007호에 따라 영업이익을 출발점으로 영업활동현금흐름을 표시하였습니다(실무 공시 시 비교표시 전기 현금흐름표도 제1118호 문단 C2에 따라 소급 재작성하여 비교표시란에 병기).")
        text("  참고: 당기순이익과 영업이익의 차이 (손익계산서 범주)")
        b0 = r[0]
        for lbl, v in c["bridge"]:
            line("  " + lbl, v, "", prior=False)
        line("  영업이익", "=SUM(C%d:C%d)" % (b0, r[0] - 1), "", True, prior=False)
        line("차이 (0 이어야 함) 영업이익 - 위 출발점", "=C%d-C%d" % (r[0] - 1, st0), "", True, chk, prior=False)
    r[0] += 1

    # (2)
    text("(2) 현금의 유입과 유출이 없는 투자·재무 거래 (제1007호 문단 43·44)", bold=True)
    head(["거래", "당기", "전기", "판정", "근거"])
    n0 = r[0]
    for x in c["nc"]:
        row = r[0]
        st(row, 2, x["tag"])
        st(row, 3, x["amount"], num=True)
        st(row, 4, None, num=True, fill=keyin)
        st(row, 5, x["verdict"], fill=(None if x["verdict"] == "주석 후보" else rev))
        st(row, 6, x["why"])
        r[0] += 1
    if r[0] > n0:
        line("주석 후보 합계", '=SUMIFS(C%d:C%d,E%d:E%d,"주석 후보")' % (n0, r[0] - 1, n0, r[0] - 1), "", True, calc,
             prior=False)
    text("  주석에 올릴지와 유의성은 회계사가 정한다. '제외 후보' 도 근거를 보고 판단한다")
    r[0] += 1

    # (3)
    text("(3) 재무활동에서 생기는 부채의 변동 (제1007호 문단 44A~44E)", bold=True)
    if c["fin_cf_int"]:
        text("  이자의 지급이 재무활동이므로 이자 지급액을 재무활동 현금흐름 열에, 미지급이자를 표에 넣었다")
    else:
        text("  이자의 지급이 영업활동이므로 미지급이자는 표에 넣지 않았다. 리스부채의 이자 지급은 '기타' 열에 있다")
    head(["구분", "기초", "재무활동 현금흐름", "신규 리스", "유동성 대체", "환율 변동", "이자비용",
          "기타", "기말", "차이 (0 이어야 함)"])
    t0 = r[0]
    for x in c["rows44"]:
        row = r[0]
        st(row, 2, x["name"])
        for i, k in enumerate(("pri", "cash", "new_lease", "current", "fx", "interest", "other", "cur")):
            st(row, 3 + i, x[k], num=True)
        st(row, 11, "=J%d-SUM(C%d:I%d)" % (row, row, row), num=True, fill=chk)
        r[0] += 1
    if r[0] > t0:
        row = r[0]
        st(row, 2, "합계", bold=True, fill=calc)
        for col in range(3, 12):
            L = chr(64 + col)
            st(row, col, "=SUM(%s%d:%s%d)" % (L, t0, L, row - 1), num=True, bold=True,
               fill=(chk if col == 11 else calc))
        r[0] += 1
        tot44 = row
        fin_disc = None
        if disc in wb.sheetnames:
            d = wb[disc]
            rr = _find_row(d, lambda v: v.startswith("재무활동현금흐름"))
            fin_disc = ("'%s'!C%d" % (disc, rr)) if rr else None
        o0 = r[0]
        for t, v in c.get("fin_other", {}).items():
            if abs(v) > EPS:
                line("  표 밖 재무활동 현금흐름: %s" % t, v, "부채가 아닌 계정의 재무활동 (자본 거래, 배당금 지급 등)",
                     prior=False)
        other = ("+SUM(C%d:C%d)" % (o0, r[0] - 1)) if r[0] > o0 else ""
        if fin_disc:
            line("차이 (0 이어야 함) 재무활동 현금흐름 열 + 표 밖 재무 - %s 재무활동현금흐름" % disc,
                 "=D%d%s-%s" % (tot44, other, fin_disc), "본문과 대사", True, chk, prior=False)
        if c["accrued"] is not None:
            line("차이 (0 이어야 함) 이자비용 열 - 손익계산서 이자비용",
                 "=H%d-%s" % (tot44, round(c["pl_int"], 2)),
                 "차입원가 자본화, 확정급여 순이자처럼 다른 계정에 붙은 이자가 있으면 그만큼 남는다", True, chk,
                 prior=False)
    else:
        text("  재무활동 부채 없음")
    for x in c["rows44"]:
        if x.get("basis"):
            text("  %s: %s" % (x["name"], x["basis"]))
    r[0] += 1

    # (4)
    text("(4) 현금및현금성자산의 구성 (제1007호 문단 45)", bold=True)
    head(["구분", "기말", "기초", "근거"])
    c0 = r[0]
    for a, pri, cur in c["cash"]:
        row = r[0]
        st(row, 2, a)
        st(row, 3, cur, num=True)
        st(row, 4, pri, num=True)
        st(row, 5, "재무상태표 계정")
        r[0] += 1
    if r[0] > c0:
        row = r[0]
        st(row, 2, "합계", bold=True, fill=calc)
        st(row, 3, "=SUM(C%d:C%d)" % (c0, row - 1), num=True, bold=True, fill=calc)
        st(row, 4, "=SUM(D%d:D%d)" % (c0, row - 1), num=True, bold=True, fill=calc)
        r[0] += 1
        if disc in wb.sheetnames:
            d = wb[disc]
            e = _find_row(d, lambda v: v.startswith("기말현금및현금성자산"))
            b = _find_row(d, lambda v: v.startswith("기초현금및현금성자산"))
            if e and b:
                line("차이 (0 이어야 함) 기말 합계 - 현금흐름표 기말현금", "=C%d-'%s'!C%d" % (row, disc, e), "",
                     True, chk, prior=False)
                line("차이 (0 이어야 함) 기초 합계 - 현금흐름표 기초현금", "=D%d-'%s'!C%d" % (row, disc, b), "",
                     True, chk, prior=False)
    text("  사용이 제한된 현금이 있으면 금액과 사유를 따로 공시한다 (제1007호 문단 48·49)")
    r[0] += 1

    # (5)
    text("(5) 공급자금융약정 (제1007호 문단 44F~44H)", bold=True)
    sfa = c["sfa"]
    if sfa is None:
        text("  해당 여부 확인 필요. 원장으로는 알 수 없다 (inputs.공급자금융약정)", fill=rev)
    elif not sfa or isinstance(sfa, str):
        text("  %s (inputs.공급자금융약정)" % (sfa or "해당 없음"))
    else:
        for k, v in (sfa.items() if isinstance(sfa, dict) else enumerate(sfa)):
            text("  %s: %s" % (k, v))
    r[0] += 1

    # (6)
    text("(6) 리스의 총 현금유출 (제1116호 문단 53⑺)", bold=True)
    head(["구분", "당기", "전기", "근거"])
    l0 = line("리스부채 원금 상환", c["lease_principal"], "리스부채 계정의 재무활동 유출")
    line("리스부채 이자 지급", c["lease_interest"],
         "리스부채 계정의 이자 지급. %s" % ("재무활동 (제1116호 문단 50⑵, 개정 제1007호. %s)" % UNVERIFIED_PARA if c["fin_cf_int"]
                                     else "이자 지급 정책을 따름 (제1116호 문단 50⑵)"))
    if c["lease_short"] is None:
        line("단기·소액·변동 리스료", 0, "키인. inputs.단기소액리스료 가 없다 (제1116호 문단 50⑶, 영업활동)",
             fill=keyin)
    else:
        line("단기·소액·변동 리스료", c["lease_short"], "inputs.단기소액리스료 (영업활동)")
    line("리스의 총 현금유출", "=SUM(C%d:C%d)" % (l0, r[0] - 1), "", True, calc)
    r[0] += 1

    if c["checks"]:
        text("확인 필요", bold=True, fill=rev)
        for i, x in enumerate(c["checks"], 1):
            text("  %d. %s" % (i, x), fill=rev)
        r[0] += 1
    text("이 시트는 주석 초안이다. 공시 문구, 유의성, 제외 후보의 처리, 기준서 문단은 회계사가 원문으로 확인한다")

    for col, w in (("A", 3), ("B", 46), ("C", 18), ("D", 18), ("E", 18), ("F", 18), ("G", 16),
                   ("H", 16), ("I", 16), ("J", 18), ("K", 18)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "C1"
    return ws


def build(wb, doc, basis, conv=None, after=None):
    """wb 에 기준별 주석 시트를 붙이고 계산 결과를 돌려준다. kgaap 이면 None."""
    if basis not in SHEET:
        return None
    c = compute(doc, basis, conv)
    write_sheet(wb, c, (doc.get("meta") or {}).get("entity", ""), after=after)
    return c


def report(c):
    if not c:
        return ""
    out = ["주석 초안 (%s)" % SHEET[c["basis"]],
           "  (1) 영업에서 창출된 현금 %s  (출발: %s %s)" % (_f(c["generated"]), c["start_label"], _f(c["start_amt"])),
           "  (2) 비현금거래 %d건 (주석 후보 %d건)" % (len(c["nc"]), sum(1 for x in c["nc"] if x["verdict"] == "주석 후보")),
           "  (3) 재무활동 부채 %d줄%s" % (len(c["rows44"]), ", 미지급이자 포함" if c["accrued"] else ""),
           "  (6) 리스 총 현금유출 %s (단기·소액 리스료 %s)" % (
               _f(c["lease_principal"] + c["lease_interest"] + (c["lease_short"] or 0)),
               "키인 필요" if c["lease_short"] is None else _f(c["lease_short"]))]
    if c["period_note"] and c["period_note"] not in c["checks"]:
        out.append("  기간: " + c["period_note"])
    for x in c["checks"]:
        out.append("  확인: " + x)
    return "\n".join(out)
