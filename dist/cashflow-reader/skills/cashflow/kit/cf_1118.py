# -*- coding: utf-8 -*-
"""제1118호 실행 모드 — 완성한 현금흐름표를 새 표시 기준 모양으로 다시 쓴다.

작성 기준은 셋 중 하나다. 스킬이 실행할 때 묻고 inputs.회계정책.기준 에 적는다.
    kifrs       K-IFRS 종전 기준 (제1001호·개정 전 제1007호, 2026년 결산까지).
                당기순이익 출발, 이자·배당 분류는 회사 회계정책
    kifrs1118   K-IFRS 제1118호 (개정 제1007호, 2027년 1월 1일 이후 시작 회계연도. 조기
                적용 가능). 영업이익 출발, 이자·배당 수취 투자·지급 재무, 법인세 영업.
                이 모듈이 그 표를 만든다
    kgaap       일반기업회계기준
    cf_run.py --basis kifrs1118 (별칭 --ifrs1118) 이면 이 모듈의 시트가 **공시용 현금흐름표**
    이고 맨 앞에 온다. 종전 기준의 '공시용(CF)' 는 전환 대사·비교용으로 남는다.

무엇이 바뀌나 (기업회계기준서 제1118호 '재무제표 표시와 공시'가 고친 제1007호)
    · 간접법의 출발점이 당기순이익에서 **영업이익**이 된다
    · 이자·배당금의 **수취는 투자활동**, 이자·배당금의 **지급은 재무활동**으로 정해진다.
      주된 사업활동이 고객에게 금융을 제공하거나 특정 자산에 투자하는 기업은 다르다
      — 이 도구는 그런 기업을 다루지 않는다
    · 법인세는 그대로 영업활동이다
    · 2027년 1월 1일 이후 시작하는 회계연도부터. 비교기간을 다시 쓴다
    문단 번호와 경과규정은 적용 시점의 기준서 원문으로 확인한다.

어떻게 하나 — 새로 판단하지 않는다
    엔진이 만든 배분(cf_work.json)을 그대로 쓴다. 현금은 한 원도 새로 만들지 않는다.

    [1] 영업이익 = 당기순이익 − (투자·재무·법인세 범주 손익)
        범주는 손익 태그로 정한다(아래 CATEGORY). 외환차이는 그 차이를 낳은 항목을
        따른다 — 차입금·사채·리스부채면 재무, 현금성자산·금융자산·투자자산이면 투자,
        나머지는 영업. 손익계산서에 제1118호 영업이익이 있으면 --operating-profit 으로
        주고, 그 값과 산출값의 차이를 띄운다
        확정급여 순이자원가(inputs.확정급여_순이자원가, 비용이면 +)를 주면 재무 범주로
        영업이익 밖에 두고 퇴직급여 가산을 같은 금액만큼 줄인다. 영업활동현금흐름은
        그대로다. 확정급여 계정이 있는데 이 값이 없으면 '참고' 한 줄을 띄운다
        (검증 실패도, 확인 필요 건수도 아니다. 시트의 영업이익 산출 아래와 실행 기록 [5-2])
    [2] 영업이익 + 영업 범주 손익조정 + 운전자본 변동 = 영업에서 창출된 현금,
        여기에 법인세 납부를 더하면 영업활동현금흐름
    [3] 직접법으로 영업에 두었던 이자·배당 수취는 투자로, 이자·배당 지급은 재무로 옮긴다
    [4] 전환 잔차 = (종전 기준 영업 − 옮긴 금액) − (영업에서 창출된 현금 + 영업에 남은 직접법).
        0 이어야 한다. 0 이 아니면 투자·재무 범주 손익 중 조정하지 않은 것이 있다
        (예: 미수이자를 조정하지 않은 이자수익 — 그 현금은 영업 안에 있다). 분개장이 있으면
        cf_journal.py --basis ifrs1118 이 이자·배당 현금을 전표 단위로 낸다
    순증감·기초·기말 현금은 바뀌지 않는다. 바뀌면 전환이 틀린 것이다.

실행
    python cf_1118.py --work cf_work.json                     (전환표만 출력)
    python cf_1118.py --work cf_work.json --xlsx 산출물.xlsx   ('공시용(CF)_1118' 시트를 맨 앞에 붙인다)
    cf_run.py --basis kifrs1118 이 산출 직후 자동으로 부른다.
    inputs.회계정책.기준 이 kifrs1118 이면 --basis 없이도 붙인다.

제1118호 영업이익은 종전의 '영업이익'과 다르다. 기타수익·기타비용(처분손익, 잡손익,
외환차이 중 영업분 …)이 영업 범주에 들어간다. 이 도구가 내는 값도 초안이다. 최종 판단은 이용하는 회계사가 한다.
최종 판단과 책임은 이용하는 회계사에게 있다.
"""
from __future__ import unicode_literals

import argparse
import io
import json
import os
import re
import sys
from collections import OrderedDict, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
for _p in (HERE, os.path.join(HERE, "engine")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from cf_common import WC_LINE  # noqa: E402  본문·주석과 같은 운전자본 소계 줄 이름

EPS = 0.5
SHEET = "공시용(CF)_1118"
TITLE_1118 = "현금흐름표 (공시용, 제1118호 표시)"
TITLE_CURRENT = "현금흐름표 (종전 기준 표시, 제1118호 전환 대사·비교용)"

# 작성 기준. 스킬이 실행할 때 묻는 세 가지다
BASES = ("kifrs", "kifrs1118", "kgaap")
BASIS_LABEL = {
    "kifrs": "K-IFRS 종전 기준 (제1001호·개정 전 제1007호, 2026년 결산까지)",
    "kifrs1118": "K-IFRS 제1118호 (개정 제1007호, 2027년 1월 1일 이후 시작 회계연도. 조기 적용 가능)",
    "kgaap": "일반기업회계기준",
}

# 손익 태그 → 범주. 위에서부터 처음 맞는 것. 태그 이름의 일부로 본다.
CATEGORY = (
    ("법인세", ("법인세비용", "법인세수익", "법인세")),
    ("투자", ("이자수익", "배당금수익", "배당수익", "지분법", "관계기업", "공동기업", "종속기업",
              "금융자산", "금융상품", "당기손익-공정가치", "당기손익인식", "단기매매", "매도가능",
              "투자부동산", "투자자산", "임대수익")),
    ("재무", ("이자비용", "리스이자", "사채상환", "사채할인", "금융부채", "전환권", "상환전환")),
)
FX_WORDS = ("외화환산", "외환차", "환산이익", "환산손실", "환율")
FIN_ACC = ("차입금", "사채", "리스부채", "유동성장기부채", "금융부채")
INV_ACC = ("금융상품", "금융자산", "예금", "대여금", "투자", "주식", "증권", "보증금")
# 확정급여제도 계정. 있으면 순이자원가를 가를 자리가 있다
DB_ACC = ("확정급여채무", "퇴직급여충당부채", "퇴직연금운용자산", "순확정급여")
DB_TAG = ("퇴직급여", "확정급여")
DB_KEY = "확정급여_순이자원가"
DB_LABEL = "확정급여 순이자원가"



def _scrub_props(path):
    """저장한 엑셀의 작성 도구 표기(docProps/app.xml)를 지운다. 못 지워도 산출물은 그대로 둔다."""
    try:
        import os as _os, sys as _sys
        _e = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), "engine")
        if _e not in _sys.path:
            _sys.path.insert(0, _e)
        from cf_common import scrub_docprops
        scrub_docprops(path)
    except Exception:
        pass

def norm(v):
    return re.sub(r"\s+", "", str(v or ""))


def fmt(v):
    return "{:,.0f}".format(v)


def norm_basis(v):
    """작성 기준 표기를 셋 중 하나로 접는다. 모르면 None.

    inputs 는 kifrs, cf_map 은 ifrs, 인자는 ifrs1118 처럼 표기가 갈려 왔다. 모두 받는다.
    """
    t = re.sub(r"[\s\-_.]", "", str(v or "")).lower()
    if not t:
        return None
    if "1118" in t:
        return "kifrs1118"
    if t in ("kifrs", "ifrs", "종전", "현행", "kifrs종전", "kifrs현행"):
        return "kifrs"
    if t in ("kgaap", "gaap", "일반기업회계기준", "일반기준"):
        return "kgaap"
    return None


def is_fx(tag):
    return any(w in norm(tag) for w in FX_WORDS)


def tag_category(tag):
    t = norm(tag)
    for cat, words in CATEGORY:
        if any(w in t for w in words):
            return cat
    return "영업"


def account_category(acc, is_cash=False):
    a = norm(acc)
    if any(w in a for w in FIN_ACC):
        return "재무"
    if is_cash or any(w in a for w in INV_ACC):
        return "투자"
    return "영업"


def income_sign(tag):
    """손익 모집단은 절대값이다. 이름으로 수익(+)·비용(−)을 가른다."""
    t = norm(tag)
    if any(w in t for w in ("손실", "비용", "차손", "상각비", "평가손")):
        return -1
    return 1


def dir_key(label):
    t = norm(label)
    if "법인세" in t:
        return "tax"
    if "이자" in t:
        return "int_out" if "지급" in t else "int_in"
    if "배당" in t:
        return "div_out" if "지급" in t else "div_in"
    return None


def db_interest_of(inputs):
    """inputs.확정급여_순이자원가 → (금액, 근거). 없거나 비었으면 (None, 근거).

    숫자 하나로 줘도 되고 {"금액": ..., "근거": "..."} 로 줘도 된다. 비용이면 +,
    순확정급여자산에서 생긴 이자수익이면 − 다.
    """
    v = (inputs or {}).get(DB_KEY)
    if v is None:
        return None, ""
    if isinstance(v, dict):
        amt = v.get("금액", v.get("amount"))
        basis = str(v.get("근거") or v.get("basis") or "")
    else:
        amt, basis = v, ""
    if amt is None or str(amt).strip() == "":
        return None, basis
    try:
        return float(amt), basis
    except (TypeError, ValueError):
        return None, basis


def db_accounts(accounts):
    """잔액이 있는 확정급여 계정 이름."""
    out = []
    for a in accounts or []:
        n = norm(a.get("account"))
        if any(w in n for w in DB_ACC) and (abs(float(a.get("cur") or 0)) > EPS
                                            or abs(float(a.get("pri") or 0)) > EPS):
            out.append(a.get("account"))
    return out


def db_note_message(names):
    return ("확정급여 계정(%s)이 있는데 순이자원가를 가르지 않았다. 제1118호에서 재무 범주이므로 "
            "보험수리적 평가보고서의 순이자를 inputs.%s 에 넣으면 영업이익 밖으로 옮긴다 "
            "(비용이면 +, 영업활동현금흐름은 그대로)" % (", ".join(names[:3]), DB_KEY))


def convert(doc, operating_profit=None, db_interest=None):
    """cf_work.json → 제1118호 현금흐름표 줄. 새 판단 없이 배분만 다시 묶는다."""
    allocs = doc.get("allocations") or []
    accounts = doc.get("accounts") or []
    inputs = doc.get("inputs") or {}
    cash_names = set(norm(a["account"]) for a in accounts if a.get("is_cash"))
    g = defaultdict(float)
    for x in allocs:
        g[x.get("group")] += float(x.get("amount") or 0)
    ni = g["NI"] if any(x.get("group") == "NI" for x in allocs) \
        else float((doc.get("meta") or {}).get("net_income") or 0)
    cur = OrderedDict([("영업", ni + g["DIR"] + g["REV"] + g["EXP"] + g["WC"]),
                       ("투자", g["INV_IN"] + g["INV_OUT"]),
                       ("재무", g["FIN_IN"] + g["FIN_OUT"]),
                       ("환율", g["FX"])])
    if db_interest is None:
        db_interest, db_basis = db_interest_of(inputs)
    else:
        db_basis = "인자로 받음"
    if db_interest is not None and abs(db_interest) <= EPS:
        db_interest = None                        # 0 은 가를 것이 없다는 뜻이다
    checks = []      # 확인 필요. 사람이 고칠 것
    notes = []       # 참고. 가르면 더 정확해지는 것 (확인 필요 건수에 넣지 않는다)

    # [1] 영업이익 — 투자·재무·법인세 범주 손익을 당기순이익에서 뺀다
    # 제1118호 문단 B65·53(2): 현금 계정에 직접 배분할 수 없어 자본(이익잉여금·당기순이익) 행에 현금 환율변동효과(FX, 해외사업환산 제외)와 반대 부호로 짝지어 둔 외화예금 환산손익은 투자 범주다
    eq_ni_accs = set(norm(a["account"]) for a in accounts if a.get("side") == "equity") | set(
        norm(x.get("account")) for x in allocs if x.get("group") == "NI"
    )
    cash_fx_rem = defaultdict(float)
    for x in allocs:
        if x.get("group") == "FX" and norm(x.get("account")) in eq_ni_accs and "해외사업" not in norm(x.get("tag")):
            cash_fx_rem[norm(x.get("account"))] += float(x.get("amount") or 0)

    def _split_fx_alloc_cats(alloc_list):
        rem_map = dict(cash_fx_rem)
        out_splits = []
        for x in alloc_list:
            if x.get("group") not in ("REV", "EXP") or not is_fx(x.get("tag")):
                continue
            amt = float(x.get("amount") or 0)
            acc_n = norm(x.get("account"))
            explicit_cat = x.get("category")
            if explicit_cat in ("투자", "재무", "영업"):
                out_splits.append((x, explicit_cat, amt))
                continue
            cat = account_category(x.get("account"), acc_n in cash_names)
            rem_fx = rem_map.get(acc_n, 0.0)
            if cat == "영업" and acc_n in eq_ni_accs and abs(amt) > EPS and abs(rem_fx) > EPS and (amt * rem_fx < 0):
                take = min(abs(amt), abs(rem_fx))
                paired_amt = take if amt > 0 else -take
                rem_amt = amt - paired_amt
                rem_map[acc_n] = rem_fx + paired_amt
                out_splits.append((x, "투자", paired_amt))
                if abs(rem_amt) > EPS:
                    out_splits.append((x, "영업", rem_amt))
            else:
                out_splits.append((x, cat, amt))
        return out_splits

    fx_splits = _split_fx_alloc_cats(allocs)
    n_items = []
    fx_alloc = defaultdict(lambda: defaultdict(float))     # 외환 태그 → 범주 → 조정액
    for x, cat, part_amt in fx_splits:
        fx_alloc[norm(x.get("tag"))][cat] += part_amt
    for p in doc.get("pl") or []:
        tag, amt = p.get("tag"), float(p.get("amount") or 0)
        if is_fx(tag):
            for cat, adj in fx_alloc.get(norm(tag), {}).items():
                if cat != "영업" and abs(adj) > EPS:
                    # 조정액은 손익을 되돌린 값이다. 손익 쪽 부호는 그 반대다
                    n_items.append({"tag": tag, "category": cat, "amount": -adj,
                                    "basis": "외환차이 중 %s 항목에서 생긴 몫 (배분 계정으로 가름)" % cat})
            continue
        cat = tag_category(tag)
        if cat != "영업":
            n_items.append({"tag": tag, "category": cat, "amount": income_sign(tag) * amt,
                            "basis": "손익계산서 (%s)" % ", ".join(p.get("accounts") or [])[:80]})
    if db_interest is not None:
        n_items.append({"tag": DB_LABEL, "category": "재무", "amount": -db_interest,
                        "basis": "inputs.%s%s" % (DB_KEY, (" (%s)" % db_basis) if db_basis else "")})
    n_total = sum(x["amount"] for x in n_items)
    o_calc = ni - n_total
    o_used = float(operating_profit) if operating_profit is not None else o_calc

    # [2] 영업 범주 손익조정 — 투자·재무·법인세 범주 태그의 조정은 뺀다
    kept = OrderedDict()
    dropped = OrderedDict()
    kept_note = {}
    fx_split_by_id = defaultdict(list)
    for x, cat, part_amt in fx_splits:
        fx_split_by_id[id(x)].append((cat, part_amt))
    for x in allocs:
        if x.get("group") not in ("REV", "EXP"):
            continue
        tag = x.get("tag") or "(태그 없음)"
        if is_fx(tag):
            for cat, part_amt in fx_split_by_id.get(id(x), [("영업", float(x.get("amount") or 0))]):
                box = kept if cat == "영업" else dropped
                box[tag] = box.get(tag, 0.0) + part_amt
        else:
            cat = tag_category(tag)
            box = kept if cat == "영업" else dropped
            box[tag] = box.get(tag, 0.0) + float(x.get("amount") or 0)
    if db_interest is not None:
        # 퇴직급여 가산에는 순이자원가가 들어 있다. 영업이익 밖으로 옮긴 만큼 덜 더한다
        key = next((t for t in kept if any(w in norm(t) for w in DB_TAG)), None)
        if key is None:
            key = "%s (재무 범주로 옮김)" % DB_LABEL
            kept[key] = 0.0
            checks.append("퇴직급여 손익조정 줄을 못 찾아 %s %s 을 따로 뺐다. 퇴직급여가 어느 태그에 "
                          "들어 있는지 확인한다" % (DB_LABEL, fmt(db_interest)))
        kept[key] -= db_interest
        kept_note[key] = "영업 범주 손익조정. %s %s 을 뺐다 (재무 범주)" % (DB_LABEL, fmt(db_interest))
        dropped[DB_LABEL] = dropped.get(DB_LABEL, 0.0) + db_interest
    else:
        names = db_accounts(accounts)
        if names:
            notes.append(db_note_message(names))

    # [3] 직접법 줄 — 이자·배당은 옮기고 법인세는 남긴다
    moved = OrderedDict()
    keep_dir = OrderedDict()
    for x in allocs:
        if x.get("group") != "DIR":
            continue
        tag, amt = x.get("tag") or "", float(x.get("amount") or 0)
        k = dir_key(tag)
        if k in ("int_in", "div_in"):
            moved.setdefault(("투자", tag), 0.0)
            moved[("투자", tag)] += amt
        elif k in ("int_out", "div_out"):
            moved.setdefault(("재무", tag), 0.0)
            moved[("재무", tag)] += amt
        else:
            keep_dir[tag] = keep_dir.get(tag, 0.0) + amt
    move_inv = sum(v for (a, _), v in moved.items() if a == "투자")
    move_fin = sum(v for (a, _), v in moved.items() if a == "재무")

    new_op = cur["영업"] - move_inv - move_fin
    cash_generated = o_used + sum(kept.values()) + g["WC"]
    parts = cash_generated + sum(keep_dir.values())
    resid = new_op - parts

    def lines_of(groups):
        d = OrderedDict()
        for x in allocs:
            if x.get("group") in groups:
                t = x.get("tag") or "(태그 없음)"
                d[t] = d.get(t, 0.0) + float(x.get("amount") or 0)
        return d

    inv_lines = lines_of(("INV_IN", "INV_OUT"))
    fin_lines = lines_of(("FIN_IN", "FIN_OUT"))
    for (act, tag), v in moved.items():
        box = inv_lines if act == "투자" else fin_lines
        box[tag] = box.get(tag, 0.0) + v
    new = OrderedDict([("영업", new_op), ("투자", cur["투자"] + move_inv),
                       ("재무", cur["재무"] + move_fin), ("환율", cur["환율"])])
    beg = sum(float(a["pri"]) for a in accounts if a.get("is_cash"))
    end = sum(float(a["cur"]) for a in accounts if a.get("is_cash"))
    net = sum(new.values())
    warnings = []
    if abs(resid) > EPS:
        warnings.append("전환 잔차 %s — 투자·재무 범주 손익 중 현금흐름표에서 조정하지 않은 것이 있다. "
                        "그 현금(예: 이자 수취)을 찾아 옮긴다. 분개장이 있으면 cf_journal --basis ifrs1118"
                        % fmt(resid))
    if operating_profit is not None and abs(o_used - o_calc) > EPS:
        warnings.append("주어진 영업이익 %s 과 산출 영업이익 %s 이 %s 다르다. 범주 판단이 갈린 손익을 찾는다"
                        % (fmt(o_used), fmt(o_calc), fmt(o_used - o_calc)))
    if abs(net - (end - beg)) > EPS:
        warnings.append("순증감 %s 이 현금 증감 %s 과 다르다 — 원래 배분이 닫히지 않았다"
                        % (fmt(net), fmt(end - beg)))
    return {"ni": ni, "n_items": n_items, "n_total": n_total, "o_calc": o_calc, "o_used": o_used,
            "o_given": operating_profit, "kept": kept, "kept_note": kept_note, "dropped": dropped,
            "wc": g["WC"], "cash_generated": cash_generated, "db_interest": db_interest,
            "keep_dir": keep_dir, "moved": [{"activity": a, "tag": t, "amount": v}
                                            for (a, t), v in moved.items()],
            "resid": resid, "current": cur, "new": new, "inv_lines": inv_lines,
            "fin_lines": fin_lines, "beg": beg, "end": end, "net": net, "warnings": warnings,
            "checks": checks, "notes": notes}


def summary(c):
    """cf_work.json 의 ifrs1118 블록. cf_recheck 가 읽는다."""
    return {"o_calc": c["o_calc"], "o_used": c["o_used"], "resid": c["resid"], "new": c["new"],
            "net": c["net"], "cash_generated": c["cash_generated"],
            "db_interest": c.get("db_interest"), "checks": list(c.get("checks") or []),
            "notes": list(c.get("notes") or [])}


def report(c):
    out = []
    w = out.append
    w("제1118호 전환 — 영업이익에서 출발, 이자·배당 수취 투자 / 지급 재무")
    w("  당기순이익                              %18s" % fmt(c["ni"]))
    for x in c["n_items"]:
        w("   − %-10s %-22s %18s" % (x["category"] + " 범주", x["tag"][:22], fmt(-x["amount"])))
    w("  영업이익 (산출)                         %18s" % fmt(c["o_calc"]))
    if c["o_given"] is not None:
        w("  영업이익 (손익계산서)                   %18s" % fmt(c["o_given"]))
    w("  영업 범주 손익조정                      %18s" % fmt(sum(c["kept"].values())))
    w("  영업활동 자산·부채의 변동               %18s" % fmt(c["wc"]))
    w("  영업에서 창출된 현금                    %18s" % fmt(c["cash_generated"]))
    for tag, v in c["keep_dir"].items():
        w("  %-36s %18s" % (tag[:36], fmt(v)))
    w("")
    w("  %-8s %18s %18s %16s" % ("활동", "종전 기준", "제1118호", "변동"))
    for k in ("영업", "투자", "재무", "환율"):
        w("  %-8s %18s %18s %16s" % (k, fmt(c["current"][k]), fmt(c["new"][k]),
                                     fmt(c["new"][k] - c["current"][k])))
    w("  %-8s %18s %18s" % ("순증감", fmt(sum(c["current"].values())), fmt(c["net"])))
    if c["moved"]:
        w("  옮긴 것: " + ", ".join("%s %s → %s" % (m["tag"], fmt(m["amount"]), m["activity"])
                                   for m in c["moved"]))
    w("  전환 잔차 %s  %s" % (fmt(c["resid"]), "OK" if abs(c["resid"]) <= EPS else "확인"))
    for x in c["warnings"]:
        w("  !! " + x)
    for x in c.get("checks") or []:
        w("  확인 필요: " + x)
    for x in c.get("notes") or []:
        w("  참고: " + x)
    return "\n".join(out)


# ------------------------------------------------------------------ 시트
def _styler():
    """하우스 서식 (나눔바른고딕 11, 음수 빨강 괄호, 머리행 검은 바탕)."""
    try:
        from cf_common import style_cell, COLOR, NUMFMT
    except Exception:                                   # 엔진 폴더 밖에서 불렸을 때
        from openpyxl.styles import Font, PatternFill, Alignment

        NUMFMT = "#,##0;[Red](#,##0);-"
        COLOR = {"header_bg": "FF000000", "header_fg": "FFFFFFFF", "check": "FFFF00",
                 "review": "FFEB9C", "calc": "DDEBF7"}

        def style_cell(cell, bold=False, numfmt=None, fill=None, fg=None, align=None,
                       wrap=False, border=False):
            cell.font = Font(name="나눔바른고딕", size=11, bold=bold, color=(fg or "FF000000"))
            if numfmt:
                cell.number_format = numfmt
            if fill:
                cell.fill = PatternFill("solid", fgColor=fill)
            if align or wrap:
                cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
            return cell
    return style_cell, COLOR, NUMFMT


def write_sheet(wb, c, entity="", disclosure_sheet=None, name=SHEET, period_label=""):
    """'공시용(CF)_1118' 시트. 줄은 값, 소계·합계는 수식이라 다시 계산해도 닫힌다."""
    style_cell, COLOR, NUMFMT = _styler()
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False

    def st(row, col, v, bold=False, num=False, fill=None, border=True, wrap=False):
        cell = ws.cell(row, col, v)
        style_cell(cell, bold=bold, numfmt=(NUMFMT if num else None), fill=fill, border=border,
                   wrap=wrap, align=("right" if num else None))
        return cell

    st(1, 2, TITLE_1118, bold=True, border=False)
    hdr_ent = ("%s  (%s)" % (entity, period_label)).strip() if period_label else entity
    st(2, 2, hdr_ent, border=False)
    st(3, 2, "(단위 : 원)", border=False)
    for col, v in ((2, "과                        목"), (3, "당기"), (4, "근거")):
        style_cell(ws.cell(4, col, v), bold=True, fill=COLOR["header_bg"], fg=COLOR["header_fg"],
                   align="center", wrap=True, border=True)
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 50
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 70
    calc, chk, rev = COLOR["calc"], COLOR["check"], COLOR.get("review", "FFEB9C")
    r = [5]

    def line(label, value, basis="", is_bold=False, fill=None):
        row = r[0]
        st(row, 2, label, bold=is_bold, fill=fill)
        st(row, 3, value, bold=is_bold, num=True, fill=fill)
        st(row, 4, basis, fill=fill if fill in (chk, rev) else None)
        r[0] += 1
        return row

    # ── 영업활동: 영업이익에서 출발해 영업에서 창출된 현금, 그 뒤 법인세 납부
    heads = {}
    heads["영업"] = line("영업활동현금흐름", None, "", True, calc)
    cg = line("  영업에서 창출된 현금", None, "영업이익 + 영업 범주 손익조정 + 자산·부채의 변동", True)
    op = line("    영업이익", c["o_used"], "당기순이익에서 투자·재무·법인세 범주 손익을 뺀 값 (아래 영업이익 산출)"
              if c["o_given"] is None else "손익계산서의 제1118호 영업이익")
    adj = line("    영업이익 조정을 위한 가감", None, "영업 범주 손익조정 (투자·재무·법인세 범주는 뺐다)", True)
    first = r[0]
    for tag, v in c["kept"].items():
        if abs(v) > EPS:
            line("      " + tag, v, c["kept_note"].get(tag, "영업 범주 손익조정 (종전 기준 표시의 가감 그대로)"))
    ws.cell(adj, 3).value = ("=SUM(C%d:C%d)" % (first, r[0] - 1)) if r[0] > first else 0
    wc = line("    " + WC_LINE, c["wc"], "종전 기준 표시와 같다")
    ws.cell(cg, 3).value = "=C%d+C%d+C%d" % (op, adj, wc)
    parts = [cg]
    for tag, v in c["keep_dir"].items():
        parts.append(line("  " + tag, v, "영업에 남는 직접법 줄 (법인세는 영업활동)"))
    if not any(dir_key(t) == "tax" for t in c["keep_dir"]):
        # 법인세 현금흐름은 별도로 표시한다 (제1007호 문단 35). 0 이어도 줄을 둔다
        parts.append(line("  법인세의 납부", 0, "당기 납부·환급 없음. 법인세 현금흐름은 별도 표시 (제1007호 문단 35)"))
    parts.append(line("  제1118호 전환 잔차 (0 이어야 함)", c["resid"],
                      "0 이 아니면 투자·재무 범주 손익 중 조정하지 않은 현금이 영업 안에 있다", fill=chk))
    ws.cell(heads["영업"], 3).value = "=" + "+".join("C%d" % p for p in parts)

    for act, box, note in (("투자", c["inv_lines"], "투자활동현금흐름"), ("재무", c["fin_lines"], "재무활동현금흐름")):
        heads[act] = line(note, None, "", True, calc)
        first = r[0]
        moved = dict((m["tag"], m["amount"]) for m in c["moved"] if m["activity"] == act)
        for tag, v in box.items():
            if abs(v) <= EPS:
                continue
            line("  " + tag, v, ("종전 기준 표시의 영업(직접법)에서 옮겼다" if tag in moved else "종전 기준 표시와 같다"))
        ws.cell(heads[act], 3).value = ("=SUM(C%d:C%d)" % (first, r[0] - 1)) if r[0] > first else 0
    fx = line("현금및현금성자산에 대한 환율변동효과", c["new"]["환율"], "종전 기준 표시와 같다")
    inc = line("현금및현금성자산의순증가(감소)", "=C%d+C%d+C%d+C%d" % (heads["영업"], heads["투자"],
                                                                  heads["재무"], fx), "", True)
    beg = line("기초현금및현금성자산", c["beg"], "종전 기준 표시와 같다")
    end = line("기말현금및현금성자산", "=C%d+C%d" % (inc, beg), "", True, calc)
    # 전기 열. 제1118호는 소급 적용하므로 비교기간도 이 표시로 다시 쓴다 (제1118호 문단 C2).
    # 반기면 전년 동기 누적기간 (제1034호 문단 20⑷). 금액은 키인, 소계·합계는 같은 수식
    import re as _re
    style_cell(ws.cell(4, 5, "전기 (재작성 · 키인 전)"), bold=True, fill=COLOR["header_bg"],
               fg=COLOR["header_fg"], align="center", wrap=True, border=True)
    ws.column_dimensions["E"].width = 20
    for row in range(5, end + 1):
        v = ws.cell(row, 3).value
        if v is None:
            continue
        if isinstance(v, str) and v.startswith("="):
            if "!" in v:
                continue
            st(row, 5, _re.sub(r"(?<![A-Za-z!$])C(\d+)", r"E\1", v), num=True,
               bold=bool(ws.cell(row, 3).font and ws.cell(row, 3).font.b))
        elif "잔차" in str(ws.cell(row, 2).value or ""):
            continue
        else:
            _kc = st(row, 5, None, num=False, fill=COLOR.get("keyin", "FFF2CC"))
            _kc.number_format = '#,##0;(#,##0);"-"' 
    r[0] += 1
    ref = None
    if disclosure_sheet and disclosure_sheet in wb.sheetnames:
        d = wb[disclosure_sheet]
        for rr in range(1, d.max_row + 1):
            if norm(d.cell(rr, 2).value) == "기말현금및현금성자산":
                ref = "'%s'!C%d" % (disclosure_sheet, rr)
                break
    if ref:
        line("차이 (0 이어야 함) 기말현금 - %s 기말현금" % disclosure_sheet, "=C%d-%s" % (end, ref),
             "전환은 현금을 바꾸지 않는다", True, chk)
    else:
        line("차이 (0 이어야 함) 기말현금 - 재무상태표 기말현금", "=C%d-%s" % (end, c["end"]),
             "전환은 현금을 바꾸지 않는다", True, chk)

    # ── 영업이익 산출
    r[0] += 1
    line("영업이익 산출", None, "당기순이익에서 투자·재무·법인세 범주 손익을 뺀다", True, calc)
    ni = line("당기순이익", c["ni"], "종전 기준 표시의 출발점")
    first = r[0]
    for x in c["n_items"]:
        _b_amt = -x["amount"]
        # 부호는 금액 칸에만 둔다. 줄 이름에 (+)/(-) 를 또 달면 음수 금액과 겹쳐 두 번 뒤집어 읽힌다
        line("  %s [%s 범주]" % (x["tag"], x["category"]), _b_amt, x["basis"])
    o = line("영업이익 (산출)", "=C%d+SUM(C%d:C%d)" % (ni, first, max(first, r[0] - 1)) if r[0] > first
             else "=C%d" % ni, "", True)
    if c["o_given"] is not None:
        line("차이 (0 이어야 함) 영업이익 (손익계산서) - 산출", "=%s-C%d" % (c["o_given"], o),
             "0 이 아니면 범주 판단을 맞춘다", fill=chk)
    for x in c.get("notes") or []:
        row = r[0]
        st(row, 2, "  참고", fill=None)
        st(row, 3, None, num=True)
        st(row, 4, x, wrap=True)
        r[0] += 1

    # ── 종전 기준 표시에서 재분류
    r[0] += 1
    line("종전 기준 표시에서 제1118호 표시로 재분류", None, "현금은 그대로, 줄만 옮긴다", True, calc)
    cur_op = line("종전 기준 영업활동현금흐름", c["current"]["영업"], "공시용(CF) (종전 기준 표시)")
    for m in c["moved"]:
        line("  %s: %s활동으로 옮김" % (m["tag"], m["activity"]), -m["amount"], "제1118호: 수취 투자, 지급 재무")
    new_op = line("제1118호 영업활동현금흐름", "=SUM(C%d:C%d)" % (cur_op, r[0] - 1), "", True)
    line("차이 (0 이어야 함) 재분류 결과 - 위 영업활동현금흐름", "=C%d-C%d" % (new_op, heads["영업"]),
         "다리표와 본표가 같은 현금에 도달해야 한다", fill=chk)

    # ── 확인 필요. 실패가 아니다. 사람이 볼 것
    if c.get("checks"):
        r[0] += 1
        line("확인 필요", None, "", True, rev)
        for i, x in enumerate(c["checks"], 1):
            row = r[0]
            st(row, 2, "  확인 %d" % i, fill=rev)
            st(row, 3, None, num=True, fill=rev)
            st(row, 4, x, fill=rev, wrap=True)
            r[0] += 1
    r[0] += 1
    st(r[0], 2, "제1118호 영업이익은 종전의 영업이익과 다르다. 기타수익·기타비용이 영업 범주에 들어간다. "
                "범주 판단과 경과규정은 기준서 원문으로 확인. 최종 판단은 이용하는 회계사", border=False)
    ws.freeze_panes = "C5"
    return ws


def make_primary(wb, disclosure_sheet=None, name=SHEET):
    """제1118호 기준이면 이 시트가 공시용 현금흐름표다. 맨 앞에 두고 종전 기준 표시에 이름표를 단다.

    시트 이름은 바꾸지 않는다. 종전 기준의 '공시용(CF)' 는 지우지 않고 전환 대사·비교용으로 남긴다.
    """
    if name not in wb.sheetnames:
        return False
    wb.move_sheet(name, offset=-wb.sheetnames.index(name))
    if disclosure_sheet and disclosure_sheet in wb.sheetnames:
        wb[disclosure_sheet]["B1"] = TITLE_CURRENT
    # 선택된 탭이 둘이면 엑셀이 시트를 묶음으로 연다. 맨 앞 하나만 고른다
    for i, w in enumerate(wb.worksheets):
        w.sheet_view.tabSelected = (i == 0)
    wb.active = 0
    wb.properties.creator = "현금흐름표 작성키트"
    wb.properties.lastModifiedBy = None
    return True


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="제1118호 표시로 현금흐름표를 다시 쓴다")
    ap.add_argument("--work", required=True, help="cf_work.json")
    ap.add_argument("--xlsx", help="산출 엑셀. 주면 '%s' 시트를 맨 앞에 붙인다" % SHEET)
    ap.add_argument("--operating-profit", type=float, help="손익계산서의 제1118호 영업이익 (있으면)")
    ap.add_argument("--db-interest", type=float,
                    help="확정급여 순이자원가 (비용이면 +). 주면 inputs.%s 보다 앞선다" % DB_KEY)
    a = ap.parse_args()
    with io.open(a.work, encoding="utf-8") as f:
        doc = json.load(f)
    c = convert(doc, a.operating_profit, a.db_interest)
    sys.stdout.write(report(c) + "\n")
    if a.xlsx:
        from openpyxl import load_workbook
        wb = load_workbook(a.xlsx)
        disc = next((n for n in wb.sheetnames if "공시용" in n and "CF" in n and n != SHEET), None)
        write_sheet(wb, c, (doc.get("meta") or {}).get("entity", ""), disc, period_label=((doc.get("meta") or {}).get("cur_period_label") or (doc.get("meta") or {}).get("period") or ""))
        make_primary(wb, disc)
        wb.save(a.xlsx)
        _scrub_props(a.xlsx)
        sys.stdout.write("시트를 붙였다: %s → %s (맨 앞, 공시용)\n" % (SHEET, a.xlsx))
    return 0 if abs(c["resid"]) <= EPS else 1


if __name__ == "__main__":
    sys.exit(main())
