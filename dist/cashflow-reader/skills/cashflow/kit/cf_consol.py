# -*- coding: utf-8 -*-
"""연결현금흐름표 — 회사 연결정산표의 조정 열을 채운다.

전제
    연결정산표에는 보통 별도 현금흐름표를 회사별로 늘어놓고 옆에 단순합산 열,
    그 옆에 연결조정 열, 마지막에 연결 열이 있다. 이 도구는 그 **이미 있는
    시트** 위에서 일한다. 새 시트를 만들어 옮겨 적지 않는다. 옮겨 적는 순간
    회사 파일과 두 벌이 되고 둘은 반드시 어긋난다.

원칙

    1  조정 열 셀에 숫자를 직접 쓰지 않는다
       시트 하단의 '연결조정 명세'에 한 줄씩 적고, 조정 열은 SUMIF 로 집계한다

    2  명세의 금액칸은 연결조정분개·내부거래 시트의 셀을 참조한다 (래퍼)
       분개가 바뀌면 현금흐름표가 따라 바뀐다

    3  가산(+) / 차감(-) 으로 적는다. 차변 / 대변이 아니다
       연결 = 단순합산 + 가산 - 차감.  모든 줄에 같은 식이 선다

    4  모든 연결조정의 현금효과 합계는 0 이다
       연결조정은 연결실체의 현금을 만들지도 없애지도 못한다

행 구조는 회사마다 천차만별이므로 행번호를 박아 넣지 않는다. 회사가 만든
집계 열의 수식을 읽어 구조를 알아낸다.

    그 열의 셀 수식이 **자기 열**을 참조하면      -> 소계행
        (=SUM(J6:J12), =J14+J22, =-SUM(J23:J30))
    참조하지 않으면                               -> 입력행
        (=SUM(C5:E5), =F15+I15, 상수)

    소계행에는 그 수식을 열만 바꿔 복제한다. 입력행에는 SUMIF 를 넣는다.

부호에 대하여
    어떤 회사는 투자·재무 유출을 음수로 적고, 어떤 회사는 양수로 적은 뒤
    소계에서 `-SUM(...)` 로 뒤집는다. 그래서 "가산 합계 = 차감 합계" 는
    보편적인 검증이 아니다. 이 도구는 **각 행이 기말현금에 들어가는 부호를
    집계 사슬에서 직접 계산해** 현금효과를 구한다. 그 합계가 0 이어야 한다.
    집계 사슬에 닿지 않는 행(부호 0)에 조정을 실으면 그것도 잡아 준다.

설정 파일 (cons.json)

    {
     "sheet": "CF합산",
     "label_col": "B",                     # 항목명이 있는 열. 기본 A
     "columns": {"단순합산":"F","가산":"L","차감":"M","연결":"N"},
     "structure_col": "J",                 # 구조를 읽을 열. 기본은 단순합산
     "rows": [5, 50],                      # 통계표 범위. 없으면 시트 전체
     "header_row": 4,                      # 열 이름을 쓸 줄
     "mirrors": [["2. 조정", 104]],         # 요약행이 상세 소계를 다시 더한 쌍
     "cash_beg": "V. 기초의 현금",
     "cash_end": "VII. 기말의 현금",
     "net_income": "1. 당기순이익",
     "net_income_ref": "연결정산표!$M$268",
     "adjustments": [
       {"line":"1. 당기순이익", "side":"차감", "name":"...",
        "amount":"연결조정분개!$F$46", "basis":"조정분개 46행 차변"}
     ],
     "cross_checks": [{"name":"...", "a":"=N5", "b":"=J5"}],
     "notes": ["판단이 필요해 넣지 않은 것"]
    }

    line 은 항목명이거나 행번호다. 같은 이름이 여러 번 나오면 "이름#2" 로 적는다.

실행

    python cf_consol.py --xlsx 연결정산표.xlsx --cons cons.json --dry-run
    python cf_consol.py --xlsx 연결정산표.xlsx --cons cons.json --out 산출.xlsx

    엑셀은 수식을 대신 계산해 주지 않으므로, 이 도구가 같은 계산을 파이썬으로
    한 번 더 해서 검증한 뒤에 쓴다. 통과 못 하면 쓰지 않는다.
"""
from __future__ import unicode_literals

import argparse
import io
import json
import os
import re
import sys
from collections import OrderedDict

EPS = 0.5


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


class Fail(Exception):
    pass


# ──────────────────────────────────────────────────────────── 수식 도구

#: 셀 참조 하나. 앞에 ! 나 영숫자가 붙은 것(다른 시트·함수명)은 제외한다
REF = re.compile(r"(?<![A-Za-z0-9_!.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\(\d])")


def has_external(f):
    return "!" in f or "[" in f


def swap_column(formula, old, new):
    """수식 안의 old 열 참조만 new 열로 바꾼다. 다른 열은 건드리지 않는다."""
    def rep(m):
        if m.group(2) != old:
            return m.group(0)
        return "%s%s%s%s" % (m.group(1), new, m.group(3), m.group(4))
    return REF.sub(rep, formula)


def refs_own_column(formula, col):
    """수식이 자기 열을 참조하는가. 소계행 판별의 전부다."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return False
    if has_external(formula):
        return False
    return any(m.group(2) == col for m in REF.finditer(formula))


_SAFE = re.compile(r"^[0-9\.\+\-\*\(\) ]*$")


def eval_arith(expr):
    if not _SAFE.match(expr):
        raise Fail("계산할 수 없는 수식이다: %s" % expr)
    if expr.strip() == "":
        return 0.0
    return float(eval(expr, {"__builtins__": {}}, {}))


def eval_in_column(formula, col, values):
    """=SUM(J6:J12) / =J14+J22 / =-SUM(J23:J30) / =SUM(J12) 을 values 로 계산한다.

    SUM 안에는 범위뿐 아니라 셀 하나나 쉼표로 나열한 셀들이 올 수 있다.
    범위만 처리하면 `=SUM(P12)` 같은 줄에서 조용히 실패하고, 그 줄이 집계
    사슬에서 끊긴 것처럼 보인다.
    """
    e = formula[1:] if formula.startswith("=") else formula
    rng = re.compile(r"^\$?%s\$?(\d+):\$?%s\$?(\d+)$" % (col, col))
    one = re.compile(r"^\$?%s\$?(\d+)$" % col)

    def sum_rep(m):
        total = 0.0
        for part in m.group(1).split(","):
            part = part.strip()
            g = rng.match(part)
            if g:
                a, b = int(g.group(1)), int(g.group(2))
                total += sum(values.get(r, 0.0) for r in range(a, b + 1))
                continue
            g = one.match(part)
            if g:
                total += values.get(int(g.group(1)), 0.0)
                continue
            try:                      # 다른 열 참조는 0, 상수는 그대로
                total += float(part)
            except Exception:
                pass
        return "(%r)" % total

    e = re.compile(r"SUM\(([^()]*)\)", re.I).sub(sum_rep, e)
    e = REF.sub(lambda m: ("(%r)" % values.get(int(m.group(4)), 0.0))
                if m.group(2) == col else m.group(0), e)
    return eval_arith(e)


class Resolver(object):
    """명세의 금액 수식을 값으로 푼다.  참조 + 사칙연산까지만 지원한다."""

    def __init__(self, wbv, default_sheet):
        self.wbv = wbv
        self.default = default_sheet

    def value(self, sheet, colrow):
        try:
            ws = self.wbv[sheet]
        except KeyError:
            raise Fail("시트를 찾지 못했다: %s" % sheet)
        v = ws[colrow].value
        if v is None:
            return 0.0
        if isinstance(v, str):
            raise Fail("숫자가 아닌 칸을 참조한다: %s!%s = %r" % (sheet, colrow, v))
        return float(v)

    def resolve(self, formula):
        e = formula[1:] if formula.startswith("=") else formula
        cell = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_가-힣]+))!"
                          r"(\$?[A-Z]{1,3}\$?\d+)")
        while True:
            m = cell.search(e)
            if not m:
                break
            sheet = (m.group(1) or "").replace("''", "'") or m.group(2)
            val = self.value(sheet, m.group(3).replace("$", ""))
            e = e[:m.start()] + ("(%r)" % val) + e[m.end():]
        e = REF.sub(lambda m: "(%r)" % self.value(
            self.default, m.group(2) + m.group(4)), e)
        return eval_arith(e)


def _col_index(letter):
    n = 0
    for ch in letter.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


# ──────────────────────────────────────────────────────────── 시트 구조

class Layout(object):
    """집계 열을 읽어 통계표의 뼈대를 알아낸다."""

    def __init__(self, ws, col_struct, col_sum, label_col="A", row_range=None):
        self.ws = ws
        self.col = col_struct
        self.label_col = label_col
        self.inputs, self.subs, self.labels = [], {}, {}
        cs, ci = _col_index(col_struct), _col_index(col_sum)
        cl = _col_index(label_col)
        lo, hi = (row_range or (1, ws.max_row))
        for r in range(lo, hi + 1):
            lab = ws.cell(r, cl).value
            if lab is None or str(lab).strip() == "":
                continue
            raw = ws.cell(r, cs).value
            if raw is None or ws.cell(r, ci).value is None:
                continue
            if isinstance(raw, str) and not raw.startswith("="):
                continue                      # 머리글 줄
            lab = str(lab).strip()
            self.labels.setdefault(lab, []).append(r)
            if refs_own_column(raw, col_struct):
                self.subs[r] = raw
            else:
                self.inputs.append(r)

    def rows(self):
        return sorted(self.inputs + list(self.subs))

    def find(self, spec):
        if isinstance(spec, int):
            return spec
        s = str(spec).strip()
        if s.isdigit():
            return int(s)
        n = 1
        if "#" in s:
            s, _, tail = s.rpartition("#")
            s, n = s.strip(), int(tail)
        got = self.labels.get(s)
        if not got:
            near = [k for k in self.labels if s and s in k]
            raise Fail("항목을 찾지 못했다: %r%s"
                       % (spec, ("  비슷한 것: " + ", ".join(near[:5]))
                          if near else ""))
        if len(got) > 1 and "#" not in str(spec):
            raise Fail("항목명이 %d 번 나온다: %r  ->  \"%s#1\" 처럼 지정한다 (행 %s)"
                       % (len(got), spec, s, ", ".join(map(str, got))))
        if n > len(got):
            raise Fail("%r 은 %d 번밖에 없다" % (s, len(got)))
        return got[n - 1]


class Chain(object):
    """입력행의 변동을 집계 사슬로 흘려 소계까지 채운다."""

    def __init__(self, lay, mirrors):
        self.lay, self.mirrors = lay, mirrors
        self.n = len(lay.subs) + len(mirrors) + 2

    def run(self, seed):
        d = dict((r, 0.0) for r in self.lay.inputs)
        d.update(seed)
        for _ in range(self.n):
            for r, f in self.lay.subs.items():
                try:
                    d[r] = eval_in_column(f, self.lay.col, d)
                except Fail:
                    pass
            for r, m in self.mirrors.items():
                d[r] = d.get(m, 0.0)
        return d

    def sign(self, row, target):
        """row 에 1 을 넣었을 때 target(기말현금)에 나타나는 부호."""
        return self.run({row: 1.0}).get(target, 0.0)


# ──────────────────────────────────────────────────────────── 제1118호 (연결)
#
# 완성한 연결 열을 제1118호 모양으로 다시 묶는다. 별도의 cf_1118 과 같은 규칙이다.
#   영업이익 = 연결 당기순이익 + 투자·재무·법인세 범주 손익의 조정액
#   영업이익 + 영업 범주 손익조정 + 자산·부채의 변동 = 영업에서 창출된 현금
#   이자·배당 수취는 투자, 지급은 재무로 옮긴다. 법인세는 영업에 남는다
# 새 숫자는 만들지 않는다. 시트의 모든 줄은 연결 열 셀을 수식으로 참조한다.
#
# cons.json 에 줄 수 있는 것 (전부 선택)
#   "ifrs1118": {
#     "범주": {"외화환산손실": "재무"}                 줄 전체의 범주
#             {"외화환산손실": {"나눔": {"재무": "=연결조정분개!$C$20"}, "근거": "..."}}
#                                                    일부만. 나머지는 영업
#     "확정급여_순이자원가": "=..." 또는 {"금액": ..., "근거": "..."}   각사 합계 (비용이면 +)
#     "영업이익_ref": "연결손익!$C$10"                연결손익계산서의 제1118호 영업이익
#     "rows": {"영업": ..., "투자": ..., "재무": ..., "손익조정": ..., "운전자본": ...}
#   }
# 외환차이 줄은 범주를 줘야 한다. 안 주면 영업으로 두고 '확인 필요'로 띄운다.
# 각사 cf_work.json 의 ifrs1118 영업이익 산출에 외환차이 몫이 나온다.

SHEET_1118 = "연결CF_1118"
CATS = ("영업", "투자", "재무", "법인세")


def _deps(formula, col):
    """소계 수식이 참조하는 자기 열의 행들."""
    e = formula[1:] if formula.startswith("=") else formula
    rng = re.compile(r"\$?%s\$?(\d+)\s*:\s*\$?%s\$?(\d+)" % (col, col))
    rows = set()
    for m in rng.finditer(e):
        a, b = sorted((int(m.group(1)), int(m.group(2))))
        rows.update(range(a, b + 1))
    for m in REF.finditer(rng.sub(" ", e)):
        if m.group(2) == col:
            rows.add(int(m.group(4)))
    return rows


def _reach(lay, mirrors, start):
    """start 줄로 모이는 입력행과 소계행."""
    ins, subs, seen = set(), set(), set()
    inputs = set(lay.inputs)

    def walk(r):
        if r in seen:
            return
        seen.add(r)
        if r in lay.subs:
            subs.add(r)
            for d in _deps(lay.subs[r], lay.col):
                walk(d)
        elif r in mirrors:
            walk(mirrors[r])
        elif r in inputs:
            ins.add(r)
    if start in lay.subs:
        for d in _deps(lay.subs[start], lay.col):
            walk(d)
    elif start is not None:
        walk(start)
    return ins, subs


def _expr(v):
    """cons.json 금액 → (수식 조각, 표시용). 숫자거나 '=' 로 시작하는 참조식."""
    if isinstance(v, (int, float)):
        return repr(float(v))
    t = str(v).strip()
    return "(%s)" % (t[1:] if t.startswith("=") else t)


def consol_1118(ws, lay, mirrors, cons, base, delta, sign, res, r_end, r_beg, r_ni, LC):
    """연결 열 → 제1118호 줄. 행번호와 부호를 같이 돌려준다 (시트는 그것으로 수식을 건다)."""
    from cf_1118 import dir_key, tag_category, is_fx, norm as n18, DB_KEY, DB_LABEL, DB_TAG
    cfg = cons.get("ifrs1118") or {}
    cl = _col_index(LC)

    enum = re.compile(r"^\s*(?:[IVX]+|\d+|[가-하])\s*[\.\)]\s*")

    def lab(r):
        """줄 이름. 회사가 붙인 번호(I. / 2. / 가.)는 뗀다. 새 표에서는 번호가 달라진다."""
        return enum.sub("", str(ws.cell(r, cl).value or "").strip())

    vals = dict((r, base.get(r, 0.0) + delta.get(r, 0.0)) for r in lay.rows())
    sg = dict((r, int(round(sign.get(r, 0.0)))) for r in lay.inputs)
    cash = dict((r, vals[r] * sg[r]) for r in lay.inputs)
    if not r_ni:
        raise Fail("제1118호 전환에는 cons.json 의 net_income(당기순이익 행)이 필요하다")

    rows_cfg = cfg.get("rows") or {}
    pool = set(lay.subs) | set(lay.inputs)

    def pick(key, pred, among):
        if rows_cfg.get(key) is not None:
            return lay.find(rows_cfg[key])
        for r in sorted(among):
            if pred(n18(lab(r))):
                return r
        return None

    r_op = pick("영업", lambda t: "영업활동" in t and "현금" in t, pool)
    r_inv = pick("투자", lambda t: "투자활동" in t and "현금" in t, pool)
    r_fin = pick("재무", lambda t: "재무활동" in t and "현금" in t, pool)
    for key, r in (("영업", r_op), ("투자", r_inv), ("재무", r_fin)):
        if r is None:
            raise Fail("제1118호 전환: %s활동 소계 줄을 못 찾았다. cons.json ifrs1118.rows.%s 에 "
                       "줄 이름을 준다" % (key, key))
    op_in, op_subs = _reach(lay, mirrors, r_op)
    r_adj = pick("손익조정", lambda t: "조정" in t or "가감" in t, op_subs)
    r_wc = pick("운전자본", lambda t: "자산" in t and "부채" in t and ("변동" in t or "증감" in t),
                op_subs)
    for key, r in (("손익조정", r_adj), ("운전자본", r_wc)):
        if r is None:
            raise Fail("제1118호 전환: 영업활동 안의 %s 소계를 못 찾았다. cons.json ifrs1118.rows.%s "
                       "에 줄 이름을 준다" % (key, key))
    live = lambda rs: set(r for r in rs if sg.get(r))
    op_in = live(op_in)
    adj_in = live(_reach(lay, mirrors, r_adj)[0])
    wc_in = live(_reach(lay, mirrors, r_wc)[0])
    inv_in = live(_reach(lay, mirrors, r_inv)[0])
    fin_in = live(_reach(lay, mirrors, r_fin)[0])
    if r_ni not in op_in:
        raise Fail("제1118호 전환: 당기순이익 행(%d)이 영업활동 집계에 없다" % r_ni)
    sections = op_in | inv_in | fin_in
    fx_in = set(r for r in lay.inputs if sg.get(r) and r not in sections
                and "환율" in n18(lab(r)))
    other = set(r for r in lay.inputs if sg.get(r) and r not in sections | fx_in | set(mirrors)
                and r not in (r_beg, r_end))
    checks, notes = [], []
    if other:
        checks.append("세 활동·환율 밖에서 기말현금에 닿는 줄이 있다: %s. 제1118호 표에서는 그대로 둔다"
                      % ", ".join("%d행 %s" % (r, lab(r)) for r in sorted(other)))

    over = {}
    for k, v in (cfg.get("범주") or {}).items():
        over[lay.find(k)] = v

    # [1] 영업이익 다리표와 영업 범주 손익조정
    bridge, kept = [], []
    for r in sorted(adj_in):
        t, a = lab(r), cash[r]
        ov = over.get(r)
        cat, split, basis = None, None, "cons.json ifrs1118.범주"
        if isinstance(ov, str):
            cat = ov
        elif isinstance(ov, dict):
            basis = ov.get("근거") or basis
            split = ov.get("나눔")
            cat = None if split else ov.get("범주")
        elif is_fx(t):
            cat = "영업"
            if abs(a) >= EPS:
                checks.append("외환차이 줄 [%s] %s 의 범주를 정하지 않아 영업으로 두었다. 차입금·사채·리스부채에서 "
                              "생긴 몫은 재무, 현금성자산·금융자산·투자자산은 투자다. 각사 cf_work.json 의 "
                              "제1118호 영업이익 산출에 몫이 나온다. cons.json ifrs1118.범주 에 준다"
                              % (t, "{:,.0f}".format(a)))
            basis = "외환차이 범주 미지정 (영업으로 둠)"
        else:
            cat = tag_category(t)
            basis = "손익 이름으로 정한 범주"
        if cat is not None and cat not in CATS:
            raise Fail("ifrs1118.범주 [%s] 의 '%s' 는 %s 중 하나여야 한다" % (t, cat, "/".join(CATS)))
        if split:
            minus = []
            rest = a
            for c2, expr in split.items():
                if c2 not in CATS or c2 == "영업":
                    raise Fail("ifrs1118.범주 [%s] 나눔의 '%s' 는 투자/재무/법인세 중 하나다" % (t, c2))
                v = res.resolve(str(expr) if not isinstance(expr, (int, float)) else repr(float(expr)))
                bridge.append({"row": None, "label": "%s 중 %s 몫" % (t, c2), "category": c2,
                               "amount": v * sg[r], "formula": "%s*%d" % (_expr(expr), sg[r]),
                               "basis": basis})
                minus.append(_expr(expr))
                rest -= v * sg[r]
            kept.append({"row": r, "label": t, "amount": rest, "minus": minus,
                         "basis": "영업 범주 몫 (%s)" % basis})
        elif cat == "영업":
            kept.append({"row": r, "label": t, "amount": a, "minus": [], "basis": basis})
        else:
            bridge.append({"row": r, "label": t, "category": cat, "amount": a, "formula": None,
                           "basis": basis})

    dbv = cfg.get(DB_KEY)
    x_expr, x_basis = (dbv.get("금액"), dbv.get("근거") or "") if isinstance(dbv, dict) else (dbv, "")
    X = None
    if x_expr is not None and str(x_expr).strip() != "":
        X = res.resolve(str(x_expr) if not isinstance(x_expr, (int, float)) else repr(float(x_expr)))
        if abs(X) < EPS:
            X = None
    if X is not None:
        bridge.append({"row": None, "label": DB_LABEL, "category": "재무", "amount": X,
                       "formula": _expr(x_expr), "basis": x_basis or "cons.json ifrs1118.%s" % DB_KEY})
        k = next((x for x in kept if any(w in n18(x["label"]) for w in DB_TAG)), None)
        if k is None:
            k = {"row": None, "label": "%s (재무 범주로 옮김)" % DB_LABEL, "amount": 0.0, "minus": [],
                 "basis": "퇴직급여 줄을 못 찾았다"}
            kept.append(k)
            checks.append("퇴직급여 손익조정 줄을 못 찾아 %s 을 따로 뺐다" % DB_LABEL)
        k["amount"] -= X
        k["minus"].append(_expr(x_expr))
        k["basis"] = "영업 범주 손익조정. %s 을 뺐다 (재무 범주)" % DB_LABEL
    elif any(any(w in n18(x["label"]) for w in DB_TAG) for x in kept):
        notes.append("퇴직급여 손익조정이 있다. 확정급여제도면 순이자원가는 제1118호에서 재무 범주이므로 "
                     "각사 보험수리적 평가보고서의 순이자 합계를 cons.json ifrs1118.%s 에 주면 영업이익 "
                     "밖으로 옮긴다 (비용이면 +, 영업활동현금흐름은 그대로)" % DB_KEY)

    O = cash[r_ni] + sum(b["amount"] for b in bridge)
    o_given = None
    if cfg.get("영업이익_ref"):
        o_given = res.resolve(str(cfg["영업이익_ref"]))
        if abs(o_given - O) >= EPS:
            checks.append("연결손익계산서 영업이익 %s 과 산출 %s 이 %s 다르다. 범주 판단이 갈린 손익을 찾는다"
                          % ("{:,.0f}".format(o_given), "{:,.0f}".format(O),
                             "{:,.0f}".format(o_given - O)))
    kept_total = sum(x["amount"] for x in kept)
    WC = sum(cash[r] for r in wc_in)
    CG = O + kept_total + WC

    # [2] 직접법 줄
    keep_dir, moved = [], []
    for r in sorted(op_in - adj_in - wc_in - {r_ni}):
        k = dir_key(lab(r))
        if k in ("int_in", "div_in"):
            moved.append({"row": r, "label": lab(r), "activity": "투자", "amount": cash[r]})
        elif k in ("int_out", "div_out"):
            moved.append({"row": r, "label": lab(r), "activity": "재무", "amount": cash[r]})
        else:
            keep_dir.append({"row": r, "label": lab(r), "amount": cash[r]})
    cur = OrderedDict([("영업", sum(cash[r] for r in op_in)), ("투자", sum(cash[r] for r in inv_in)),
                       ("재무", sum(cash[r] for r in fin_in)), ("환율", sum(cash[r] for r in fx_in))])
    mv = dict((a, sum(m["amount"] for m in moved if m["activity"] == a)) for a in ("투자", "재무"))
    new_op = CG + sum(x["amount"] for x in keep_dir)
    resid = cur["영업"] - mv["투자"] - mv["재무"] - new_op
    new = OrderedDict([("영업", new_op), ("투자", cur["투자"] + mv["투자"]),
                       ("재무", cur["재무"] + mv["재무"]), ("환율", cur["환율"])])
    net = sum(new.values())
    beg = vals.get(r_beg) if r_beg else None
    end = vals.get(r_end)
    if beg is not None and abs(net - (end - beg)) >= EPS:
        checks.append("제1118호 순증감 %s 이 연결 기말·기초 차이 %s 와 다르다"
                      % ("{:,.0f}".format(net), "{:,.0f}".format(end - beg)))

    def sub_sign(r, members):
        v, c = vals.get(r, 0.0), sum(cash[x] for x in members)
        if abs(v - c) < EPS:
            return 1
        if abs(v + c) < EPS:
            return -1
        return None

    return {"ni": cash[r_ni], "r_ni": r_ni, "sg": sg, "bridge": bridge, "o": O, "o_given": o_given,
            "kept": kept, "wc": WC, "wc_rows": sorted(wc_in), "r_wc": r_wc,
            "wc_sign": sub_sign(r_wc, wc_in), "cg": CG, "keep_dir": keep_dir, "moved": moved,
            "current": cur, "new": new, "net": net, "resid": resid, "beg": beg, "end": end,
            "r_beg": r_beg, "r_end": r_end, "r_op": r_op, "op_sign": sub_sign(r_op, op_in),
            "op_rows": sorted(op_in), "inv_rows": [r for r in sorted(inv_in)],
            "fin_rows": [r for r in sorted(fin_in)], "fx_rows": sorted(fx_in),
            "labels": dict((r, lab(r)) for r in lay.rows()), "checks": checks, "notes": notes,
            "rows_found": {"영업": r_op, "투자": r_inv, "재무": r_fin, "손익조정": r_adj,
                           "운전자본": r_wc}}


def report_1118(c):
    f = lambda v: "{:,.0f}".format(v)
    W("\n[5] 제1118호 표시 (연결 열을 다시 묶는다. 현금은 그대로)\n")
    W("    줄: %s\n" % ", ".join("%s %d행" % (k, v) for k, v in c["rows_found"].items()))
    W("    %-40s %18s\n" % ("연결 당기순이익", f(c["ni"])))
    for b in c["bridge"]:
        W("     (+) %-35s %18s\n" % (("%s [%s]" % (b["label"], b["category"]))[:35], f(b["amount"])))
    W("    %-40s %18s\n" % ("연결 영업이익 (산출)", f(c["o"])))
    if c["o_given"] is not None:
        W("    %-40s %18s\n" % ("연결 영업이익 (손익계산서)", f(c["o_given"])))
    W("    %-40s %18s\n" % ("영업 범주 손익조정", f(sum(x["amount"] for x in c["kept"]))))
    W("    %-40s %18s\n" % ("영업활동 자산·부채의 변동", f(c["wc"])))
    W("    %-40s %18s\n" % ("영업에서 창출된 현금", f(c["cg"])))
    for x in c["keep_dir"]:
        W("    %-40s %18s\n" % (x["label"][:40], f(x["amount"])))
    W("\n    %-8s %18s %18s %16s\n" % ("활동", "종전 기준", "제1118호", "변동"))
    for k in ("영업", "투자", "재무", "환율"):
        W("    %-8s %18s %18s %16s\n" % (k, f(c["current"][k]), f(c["new"][k]),
                                       f(c["new"][k] - c["current"][k])))
    W("    %-8s %18s %18s\n" % ("순증감", f(sum(c["current"].values())), f(c["net"])))
    if c["moved"]:
        W("    옮긴 것: %s\n" % ", ".join("%s %s → %s" % (m["label"], f(m["amount"]), m["activity"])
                                       for m in c["moved"]))
    W("    전환 잔차 %s  %s\n" % (f(c["resid"]), "OK" if abs(c["resid"]) < EPS else "확인"))
    for x in c["checks"]:
        W("    확인 필요: %s\n" % x)
    for x in c["notes"]:
        W("    참고: %s\n" % x)
    W("\n    요약 (회귀 대사용)\n")
    for k, v in (("영업이익", c["o"]), ("영업에서창출된현금", c["cg"]), ("영업", c["new"]["영업"]),
                 ("투자", c["new"]["투자"]), ("재무", c["new"]["재무"]), ("환율", c["new"]["환율"]),
                 ("순증감", c["net"]), ("잔차", c["resid"])):
        W("    1118:%s %18s\n" % (k, f(v)))


def write_1118(wb, c, sheet, CJ, entity="", name=SHEET_1118):
    """연결 열을 수식으로 참조하는 제1118호 연결현금흐름표. 옮겨 적지 않는다."""
    here = os.path.dirname(os.path.abspath(__file__))
    for p in (here, os.path.join(here, "engine")):
        if p not in sys.path:
            sys.path.insert(0, p)
    from cf_1118 import _styler
    style_cell, COLOR, NUMFMT = _styler()
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name, wb.sheetnames.index(sheet))
    ws.sheet_view.showGridLines = False
    q = "'%s'" % sheet.replace("'", "''")
    calc, chk, rev = COLOR["calc"], COLOR["check"], COLOR.get("review", "FFEB9C")

    def ref(r, s=None):
        s = c["sg"].get(r, 1) if s is None else s
        t = "%s!%s%d" % (q, CJ, r)
        return t if s >= 0 else "-" + t

    def plus(terms):
        out = ""
        for i, t in enumerate(terms):
            out += t if (i == 0 or t.startswith("-")) else "+" + t
        return "=" + (out or "0")

    def st(row, col, v, bold=False, num=False, fill=None, border=True, wrap=False):
        cell = ws.cell(row, col, v)
        style_cell(cell, bold=bold, numfmt=(NUMFMT if num else None), fill=fill, border=border,
                   wrap=wrap, align=("right" if num else None))
        return cell

    st(1, 2, "연결현금흐름표 (공시용, 제1118호 표시)", bold=True, border=False)
    st(2, 2, entity, border=False)
    st(3, 2, "(단위 : 원)  모든 줄은 '%s' 시트 연결 열(%s)을 수식으로 참조" % (sheet, CJ), border=False)
    for col, v in ((2, "과                        목"), (3, "당기"), (4, "근거")):
        style_cell(ws.cell(4, col, v), bold=True, fill=COLOR["header_bg"], fg=COLOR["header_fg"],
                   align="center", wrap=True, border=True)
    for col, wdt in (("A", 3), ("B", 50), ("C", 20), ("D", 60), ("E", 20), ("F", 10)):
        ws.column_dimensions[col].width = wdt
    r = [5]

    def line(label, value, basis="", bold=False, fill=None):
        row = r[0]
        st(row, 2, label, bold=bold, fill=fill)
        st(row, 3, value, bold=bold, num=True, fill=fill)
        st(row, 4, basis, fill=fill if fill in (chk, rev) else None)
        r[0] += 1
        return row

    rowtxt = lambda rr: "%s %d행" % (sheet, rr)
    h_op = line("영업활동현금흐름", None, "", True, calc)
    cg = line("  영업에서 창출된 현금", None, "영업이익 + 영업 범주 손익조정 + 자산·부채의 변동", True)
    op = line("    영업이익", None, "아래 영업이익 산출")
    adj = line("    영업이익 조정을 위한 가감", None, "영업 범주 손익조정", True)
    first = r[0]
    for x in c["kept"]:
        terms = [ref(x["row"])] if x["row"] else []
        terms += ["-%s" % m for m in x["minus"]]
        line("      " + x["label"], plus(terms), ("%s. %s" % (rowtxt(x["row"]), x["basis"]))
             if x["row"] else x["basis"])
    ws.cell(adj, 3).value = ("=SUM(C%d:C%d)" % (first, r[0] - 1)) if r[0] > first else 0
    if c["wc_sign"] is not None:
        wc = line("    영업활동으로 인한 자산·부채의 변동", "=%s" % ref(c["r_wc"], c["wc_sign"]),
                  rowtxt(c["r_wc"]))
    else:
        wc = line("    영업활동으로 인한 자산·부채의 변동", plus([ref(x) for x in c["wc_rows"]]),
                  "운전자본 줄 합계")
    ws.cell(cg, 3).value = "=C%d+C%d+C%d" % (op, adj, wc)
    parts = [cg]
    for x in c["keep_dir"]:
        parts.append(line("  " + x["label"], "=%s" % ref(x["row"]), "%s. 영업에 남는다" % rowtxt(x["row"])))
    resid = line("  제1118호 전환 잔차 (0 이어야 함)", None,
                 "0 이 아니면 영업 줄을 다 가르지 못했다", fill=chk)
    parts.append(resid)
    ws.cell(h_op, 3).value = "=" + "+".join("C%d" % p for p in parts)

    heads = {}
    for act, rows in (("투자", c["inv_rows"]), ("재무", c["fin_rows"])):
        heads[act] = line("%s활동현금흐름" % act, None, "", True, calc)
        first = r[0]
        for rr in rows:
            line("  " + c["labels"][rr], "=%s" % ref(rr), rowtxt(rr))
        for m in c["moved"]:
            if m["activity"] == act:
                line("  " + m["label"], "=%s" % ref(m["row"]),
                     "%s. 종전 기준 표시의 영업에서 옮겼다" % rowtxt(m["row"]))
        ws.cell(heads[act], 3).value = ("=SUM(C%d:C%d)" % (first, r[0] - 1)) if r[0] > first else 0
    fx = line("현금및현금성자산의 환율변동효과", plus([ref(x) for x in c["fx_rows"]]),
              ", ".join(rowtxt(x) for x in c["fx_rows"]))
    inc = line("현금및현금성자산의 순증감", "=C%d+C%d+C%d+C%d" % (h_op, heads["투자"], heads["재무"], fx),
               "", True)
    beg = line("기초 현금및현금성자산", ("=%s!%s%d" % (q, CJ, c["r_beg"])) if c["r_beg"] else c["beg"] or 0,
               rowtxt(c["r_beg"]) if c["r_beg"] else "")
    end = line("기말 현금및현금성자산", "=C%d+C%d" % (inc, beg), "", True, calc)

    r[0] += 1
    line("영업이익 산출", None, "투자·재무·법인세 범주 손익의 조정액을 연결 당기순이익에 더한다", True, calc)
    ni = line("연결 당기순이익", "=%s" % ref(c["r_ni"]), rowtxt(c["r_ni"]))
    first = r[0]
    for b in c["bridge"]:
        v = ("=%s" % ref(b["row"])) if b["row"] else "=%s" % b["formula"]
        line("  (+) %s [%s 범주]" % (b["label"], b["category"]), v,
             ("%s. %s" % (rowtxt(b["row"]), b["basis"])) if b["row"] else b["basis"])
    o = line("연결 영업이익 (산출)", ("=C%d+SUM(C%d:C%d)" % (ni, first, r[0] - 1)) if r[0] > first
             else "=C%d" % ni, "", True)
    ws.cell(op, 3).value = "=C%d" % o
    for x in c["notes"]:
        row = r[0]
        st(row, 2, "  참고")
        st(row, 3, None, num=True)
        st(row, 4, x)
        r[0] += 1

    r[0] += 1
    line("종전 기준 표시에서 제1118호 표시로 재분류", None, "현금은 그대로, 줄만 옮긴다", True, calc)
    cur_op = line("종전 기준 영업활동현금흐름",
                  ("=%s" % ref(c["r_op"], c["op_sign"])) if c["op_sign"] is not None
                  else plus([ref(x) for x in c["op_rows"]]), rowtxt(c["r_op"]))
    for m in c["moved"]:
        line("  %s: %s활동으로 옮김" % (m["label"], m["activity"]),
             "=-(%s)" % ref(m["row"]), rowtxt(m["row"]))
    recl = line("제1118호 영업활동현금흐름", "=SUM(C%d:C%d)" % (cur_op, r[0] - 1), "", True)
    ws.cell(resid, 3).value = "=C%d-(%s)" % (recl, "+".join("C%d" % p for p in parts[:-1]))

    # 검증 블록. 판정 칸은 cf_recalc 가 찾아 다시 계산한다 (항목 B, 값 C·D, 차이 E, 판정 F)
    r[0] += 1
    v0 = r[0]
    for col, t in ((2, "검증 항목"), (3, "값 1"), (4, "값 2"), (5, "차이"), (6, "판정")):
        style_cell(ws.cell(v0, col, t), bold=True, fill=COLOR["header_bg"], fg=COLOR["header_fg"],
                   align="center", border=True)
    r[0] += 1
    items = [("제1118호 전환 잔차 = 0", "=C%d" % resid, 0),
             ("기말현금 = 연결정산표 기말현금", "=C%d" % end, "=%s!%s%d" % (q, CJ, c["r_end"])),
             ("재분류 결과 = 영업활동현금흐름", "=C%d" % recl, "=C%d" % h_op)]
    if c["o_given"] is not None:
        items.append(("연결 영업이익 = 연결손익계산서", "=C%d" % o, c["o_given"]))
    for label, a1, a2 in items:
        row = r[0]
        st(row, 2, label, fill=chk)
        st(row, 3, a1, num=True)
        st(row, 4, a2, num=True)
        st(row, 5, "=C%d-D%d" % (row, row), num=True, fill=chk)
        st(row, 6, '=IF(ABS(E%d)<0.5,"OK","차이")' % row, bold=True)
        r[0] += 1
    if c["checks"]:
        r[0] += 1
        line("확인 필요", None, "", True, rev)
        for i, x in enumerate(c["checks"], 1):
            row = r[0]
            st(row, 2, "  확인 %d" % i, fill=rev)
            st(row, 3, None, num=True, fill=rev)
            st(row, 4, x, fill=rev, wrap=False)
            r[0] += 1
    r[0] += 1
    st(r[0], 2, "제1118호 영업이익은 종전의 영업이익과 다르다. 범주 판단과 경과규정은 기준서 원문으로 확인. "
                "최종 판단은 이용하는 회계사", border=False)
    ws.freeze_panes = "C5"
    return ws


# ──────────────────────────────────────────────────────────── 본체

def run(xlsx, out, cons, dry=False, basis=None, collect=None):
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    except ImportError:
        raise Fail("openpyxl 이 없다.  pip install openpyxl")

    sheet = cons.get("sheet")
    cols = cons.get("columns") or {}
    CS, CD, CC, CJ = (cols.get("단순합산"), cols.get("가산"),
                      cols.get("차감"), cols.get("연결"))
    if not (sheet and CS and CD and CC and CJ):
        raise Fail("cons.json 에 sheet 와 columns(단순합산·가산·차감·연결) 가 있어야 한다")
    CX = cons.get("structure_col") or CS
    LC = cons.get("label_col") or "A"

    wb = load_workbook(xlsx)
    wbv = load_workbook(xlsx, data_only=True)
    if sheet not in wb.sheetnames:
        raise Fail("시트가 없다: %s  (있는 것: %s)" % (sheet, ", ".join(wb.sheetnames)))
    ws, wsv = wb[sheet], wbv[sheet]
    rr = cons.get("rows")
    lay = Layout(ws, CX, CS, LC, tuple(rr) if rr else None)
    if not lay.inputs:
        raise Fail("입력행을 하나도 찾지 못했다. structure_col/label_col 을 본다")
    W("[1] 구조: 입력행 %d, 소계행 %d  (%s열의 수식으로 판별, 항목명은 %s열)\n"
      % (len(lay.inputs), len(lay.subs), CX, LC))

    mirrors = {}
    for a, b in (cons.get("mirrors") or []):
        mirrors[lay.find(a)] = lay.find(b)
    chain = Chain(lay, mirrors)

    ci_s, cl = _col_index(CS), _col_index(LC)
    base = {}
    for r in lay.rows():
        v = wsv.cell(r, ci_s).value
        base[r] = float(v) if isinstance(v, (int, float)) else 0.0

    r_end = lay.find(cons["cash_end"]) if cons.get("cash_end") else None
    r_beg = lay.find(cons["cash_beg"]) if cons.get("cash_beg") else None
    r_ni = lay.find(cons["net_income"]) if cons.get("net_income") else None
    if not r_end:
        raise Fail("cash_end 가 있어야 한다. 현금 항등식을 걸 자리다")
    sign = dict((r, chain.sign(r, r_end)) for r in lay.inputs)

    # 요약행이 상세 소계와 같은 금액이면 알려 준다. mirrors 를 빠뜨리기 쉽다
    for r in lay.inputs:
        v = base.get(r, 0.0)
        if abs(v) < 1 or r in mirrors:
            continue
        for s in lay.subs:
            if abs(base.get(s, 0.0) - v) < EPS:
                W("    ? %d행 '%s' 이 %d행 '%s' 소계와 금액이 같다. "
                  "mirrors 에 넣어야 하는 것 아닌가\n"
                  % (r, ws.cell(r, cl).value, s, ws.cell(s, cl).value))
                break

    # ── 머리글
    renamed = []
    if cons.get("rename_headers", True):
        lab_d, lab_c, lab_j = (cons.get("header_labels")
                               or ["가산(+)", "차감(-)", "연결"])[:3]
        merged = set()
        for m_ in ws.merged_cells.ranges:
            for row_ in ws[str(m_)]:
                for c_ in row_:
                    merged.add(c_.coordinate)
        hr = cons.get("header_row")
        scan = [hr] if hr else range(1, min(lay.rows()))
        for r in scan:
            for col, new in ((CD, lab_d), (CC, lab_c), (CJ, lab_j)):
                cell = ws["%s%d" % (col, r)]
                old = cell.value
                if cell.coordinate in merged:
                    continue              # 두 열을 아우르는 묶음 제목이다
                if not isinstance(old, str) and old is not None:
                    continue              # 숫자·날짜
                if isinstance(old, str) and len(old.strip()) > 12:
                    continue              # 설명문
                if col == CJ:
                    # 연결 열 이름은 회사가 지은 것이 대개 더 낫다.
                    # header_row 를 준 새 열이 비어 있을 때만 채운다
                    if not hr or old is not None:
                        continue
                elif old is None and not hr:
                    continue              # 자동 탐색일 때는 빈 칸을 건드리지 않는다
                if (old or "").strip() == new:
                    continue
                cell.value = new
                renamed.append((col, r, (old or "").strip(), new))
    for col, r, old, new in renamed:
        W("    머리글 %s%d: %s-> '%s'\n"
          % (col, r, ("'%s' " % old) if old else "", new))

    # ── 조정 열·연결 열
    legs = cons.get("adjustments") or []
    if not legs:
        raise Fail("adjustments 가 비어 있다")
    last = max(lay.rows())
    R0 = max(ws.max_row, last) + 14
    SPARE = int(cons.get("spare_rows", 8))
    R1 = R0 + len(legs) + SPARE - 1
    TOT = R1 + 2
    rng = lambda c: "$%s$%d:$%s$%d" % (c, R0, c, R1)

    for r in lay.inputs:
        if r in mirrors:
            m = mirrors[r]
            ws["%s%d" % (CD, r)] = "=%s%d" % (CD, m)
            ws["%s%d" % (CC, r)] = "=%s%d" % (CC, m)
        else:
            ws["%s%d" % (CD, r)] = "=SUMIF(%s,ROW(),%s)" % (rng("A"), rng("E"))
            ws["%s%d" % (CC, r)] = "=SUMIF(%s,ROW(),%s)" % (rng("A"), rng("F"))
        ws["%s%d" % (CJ, r)] = "=%s%d+%s%d-%s%d" % (CS, r, CD, r, CC, r)
    for r, f in lay.subs.items():
        ws["%s%d" % (CD, r)] = swap_column(f, CX, CD)
        ws["%s%d" % (CC, r)] = swap_column(f, CX, CC)
        ws["%s%d" % (CJ, r)] = swap_column(f, CX, CJ)

    # ── 파이썬으로 같은 계산을 해서 검증한다
    res = Resolver(wbv, sheet)
    add, sub = {}, {}
    for a in legs:
        r = lay.find(a.get("line"))
        if r in lay.subs:
            raise Fail("%d행 '%s' 은 소계행이다. 조정은 입력행에만 넣는다"
                       % (r, ws.cell(r, cl).value))
        if r in mirrors:
            raise Fail("%d행 '%s' 은 다른 소계를 비추는 줄이다. 상세행에 넣는다"
                       % (r, ws.cell(r, cl).value))
        if abs(sign.get(r, 0.0)) < 0.5:
            raise Fail("%d행 '%s' 은 기말현금 집계에 닿지 않는다. 행을 잘못 골랐다"
                       % (r, ws.cell(r, cl).value))
        side = str(a.get("side") or "").strip()
        if side not in ("가산", "차감"):
            raise Fail("side 는 가산 또는 차감이다: %r" % a.get("side"))
        v = res.resolve(a.get("amount") or "0")
        tgt = add if side == "가산" else sub
        tgt[r] = tgt.get(r, 0.0) + v
        a["_row"], a["_val"], a["_sign"] = r, v, sign[r]
        a["_cash"] = v * sign[r] * (1.0 if side == "가산" else -1.0)

    delta = chain.run(dict((r, add.get(r, 0.0) - sub.get(r, 0.0))
                           for r in lay.inputs))

    # ── 검증
    checks = []

    def chk(kind, name, a, b, note=""):
        checks.append((kind, name, a, b, a - b, abs(a - b) < EPS, note))

    tot_add, tot_sub = sum(add.values()), sum(sub.values())
    tot_cash = sum(a["_cash"] for a in legs)
    chk("현금", "연결조정의 현금효과 합계 = 0", tot_cash, 0.0,
        "연결조정은 연결실체의 현금을 만들지도 없애지도 못한다")
    chk("현금", "연결 기말현금 = 단순합산 기말현금",
        base[r_end] + delta[r_end], base[r_end])
    if r_beg:
        chk("현금", "연결 기초현금 = 단순합산 기초현금",
            base[r_beg] + delta[r_beg], base[r_beg])
    if r_ni and cons.get("net_income_ref"):
        chk("손익", "연결 당기순이익 = 연결손익", base[r_ni] + delta[r_ni],
            res.resolve(cons["net_income_ref"]), cons["net_income_ref"])
    for a, b in (cons.get("mirrors") or []):
        ra, rb = lay.find(a), lay.find(b)
        chk("구조", "%s = %d행 소계" % (a, rb),
            base[ra] + delta[ra], base[rb] + delta[rb])
    # 대사식의 왼쪽은 조정 **후** 값으로 풀어야 한다. 연결 열을 가리키는
    # 참조를 (단순합산 + 조정) 으로 바꿔 넣는다. `=N5` 뿐 아니라 `=P10-P64`
    # 처럼 여러 줄을 더하고 빼는 식도 그대로 풀린다. 캐시값으로 풀면 조정
    # 전 숫자가 나와서 멀쩡한 산출물이 틀린 것처럼 보인다.
    def adjusted(expr):
        e = str(expr).strip()
        e = e[1:] if e.startswith("=") else e
        if has_external(e) or not re.search(r"%s\$?\d+" % CJ, e):
            return None

        def rep(m):
            if m.group(2) != CJ:
                return m.group(0)
            r = int(m.group(4))
            return "(%r)" % (base.get(r, 0.0) + delta.get(r, 0.0))
        return eval_arith(REF.sub(rep, e))

    for c in (cons.get("cross_checks") or []):
        a_val = adjusted(c["a"])
        if a_val is None:
            a_val = res.resolve(c["a"])
        chk("대사", c.get("name") or "", a_val, res.resolve(c["b"]),
            c.get("note", ""))
    ok = all(c[5] for c in checks)

    # ── 보고
    W("\n[2] 조정 %d줄, %d개 행\n" % (len(legs), len(set(a["_row"] for a in legs))))
    W("    가산 %18s   차감 %18s   현금효과 %14s\n"
      % ("{:,.0f}".format(tot_add), "{:,.0f}".format(tot_sub),
         "{:,.0f}".format(tot_cash)))
    if any(s < 0 for s in sign.values()):
        W("    (유출을 양수로 적고 소계에서 뒤집는 줄이 있다. 가산·차감 합계는 "
          "같지 않은 것이 정상이다)\n")
    W("\n[3] 통계표\n")
    W("    %-40s %18s %16s %18s\n" % ("구분", "단순합산", "연결조정", "연결"))
    for r in lay.rows():
        d = delta.get(r, 0.0)
        if abs(d) < EPS and r not in lay.subs:
            continue
        W("    %-40s %18s %16s %18s\n"
          % (str(ws.cell(r, cl).value).strip()[:40], "{:,.0f}".format(base[r]),
             "{:,.0f}".format(d) if abs(d) >= EPS else "",
             "{:,.0f}".format(base[r] + d)))
    W("\n[4] 검증\n")
    for kind, name, a, b, d, good, note in checks:
        W("    [%s] %-38s %18s %18s%s\n"
          % ("OK" if good else "차이", name[:38], "{:,.0f}".format(a),
             "{:,.0f}".format(b),
             "" if good else "  차이 {:,.0f}".format(d)))
    if not ok:
        raise Fail("검증을 통과하지 못했다. 엑셀은 쓰지 않았다")
    W("    -> 모두 통과\n")

    # ── 제1118호. 검증을 통과한 연결 열을 다시 묶는다
    r18 = None
    if basis == "kifrs1118":
        r18 = consol_1118(ws, lay, mirrors, cons, base, delta, sign, res, r_end, r_beg, r_ni, LC)
        report_1118(r18)
        if collect is not None:
            collect["ifrs1118"] = r18
    if dry:
        W("\n--dry-run 이라 파일을 쓰지 않았다\n")
        return 0

    # ── 명세·검증 블록
    thin = Side(style="thin", color="BFBFBF")
    BOX = Border(thin, thin, thin, thin)
    HEAD, NOTE = "D9E1F2", "FFF2CC"
    NUM = '#,##0;(#,##0);"-"'

    def put(r, c, v, bold=False, fill=None, num=False, wrap=False, sz=9):
        x = ws.cell(r, c, value=v)
        x.font = Font(name="맑은 고딕", size=sz, bold=bold)
        x.border = BOX
        if fill:
            x.fill = PatternFill("solid", fgColor=fill)
        if num:
            x.number_format = NUM
        x.alignment = Alignment(vertical="center", wrap_text=wrap)
        return x

    for r in lay.rows():
        for c in (CD, CC, CJ):
            ws["%s%d" % (c, r)].number_format = NUM

    PREAMBLE = [
        "원칙 1  %s·%s 셀에는 숫자를 직접 쓰지 않는다. 조정은 이 명세에만 적는다" % (CD, CC),
        "원칙 2  금액칸은 연결조정분개·내부거래 시트의 셀을 참조한다. 원천이 바뀌면 따라 바뀐다",
        "원칙 3  %s = 그 줄에 가산(+), %s = 차감(-),  %s = %s + %s - %s"
        % (CD, CC, CJ, CS, CD, CC),
        "원칙 4  현금효과 합계 = 0. 연결조정은 연결실체의 현금을 만들지도 없애지도 못한다",
        "        현금효과 = (가산-차감) x 부호.  부호는 그 줄이 기말현금에 들어가는 방향이다",
        "        (유출을 양수로 적고 소계에서 -SUM 으로 뒤집는 줄은 부호가 -1 이다)",
        "        조정을 더하려면 빈 줄에 CF행·금액수식만 적으면 통계표에 자동 반영된다",
    ]
    # 머리말 줄 수가 바뀌어도 명세 첫 줄이 R0 에 오도록 거꾸로 계산한다
    h = R0 - len(PREAMBLE) - 3
    put(h, 1, "■ 연결조정 명세  —  %s·%s 열은 이 표를 SUMIF 로 집계한 것이다"
        % (CD, CC), bold=True, fill=HEAD, sz=10)
    for c in range(2, 9):
        put(h, c, None, fill=HEAD)
    for t in PREAMBLE:
        h += 1
        put(h, 1, t)
    h += 2
    for i, t in enumerate(("CF행", "구분", "조정 내용", "대상 항목", "가산(+)",
                           "차감(-)", "현금효과", "근거"), 1):
        put(h, i, t, bold=True, fill=HEAD)
    if h + 1 != R0:
        raise Fail("명세 자리 계산이 어긋났다 (%d != %d)" % (h + 1, R0))

    for i, a in enumerate(legs):
        r = R0 + i
        put(r, 1, a["_row"])
        put(r, 2, a["side"])
        put(r, 3, a.get("name") or "")
        put(r, 4, "=INDEX($%s$1:$%s$%d,A%d)" % (LC, LC, last, r))
        amt = a["amount"] if str(a["amount"]).startswith("=") else "=" + a["amount"]
        put(r, 5 if a["side"] == "가산" else 6, amt, num=True)
        put(r, 6 if a["side"] == "가산" else 5, None, num=True)
        put(r, 7, "=(SUM(E%d)-SUM(F%d))*%d" % (r, r, int(round(a["_sign"]))),
            num=True)
        put(r, 8, a.get("basis") or "", wrap=True)
    for r in range(R0 + len(legs), R1 + 1):
        for c in range(1, 9):
            put(r, c, None, num=(c in (5, 6, 7)))

    for c in (1, 2, 4):
        put(TOT, c, None, fill=HEAD)
    put(TOT, 3, "합  계", bold=True, fill=HEAD)
    put(TOT, 5, "=SUM(%s)" % rng("E"), bold=True, fill=HEAD, num=True)
    put(TOT, 6, "=SUM(%s)" % rng("F"), bold=True, fill=HEAD, num=True)
    put(TOT, 7, "=SUM(%s)" % rng("G"), bold=True, fill=HEAD, num=True)
    put(TOT, 8, "현금효과 합계는 0 이어야 한다", fill=HEAD)

    v = TOT + 2
    put(v, 1, "■ 검  증", bold=True, fill=HEAD, sz=10)
    for c in range(2, 9):
        put(v, c, None, fill=HEAD)
    v += 1
    for i, t in enumerate(("구분", "항목", "값 1", "값 2", "차이", "판정", "", "의미"), 1):
        put(v, i, t, bold=True, fill=HEAD)

    xl = [("현금", "연결조정의 현금효과 합계 = 0", "=G%d" % TOT, "0",
           "연결조정은 연결실체의 현금을 만들지도 없애지도 못한다"),
          ("현금", "연결 기말현금 = 단순합산 기말현금",
           "=%s%d" % (CJ, r_end), "=%s%d" % (CS, r_end), "")]
    if r_beg:
        xl.append(("현금", "연결 기초현금 = 단순합산 기초현금",
                   "=%s%d" % (CJ, r_beg), "=%s%d" % (CS, r_beg), ""))
    if r_ni and cons.get("net_income_ref"):
        xl.append(("손익", "연결 당기순이익 = 연결손익", "=%s%d" % (CJ, r_ni),
                   "=" + cons["net_income_ref"].lstrip("="),
                   cons["net_income_ref"]))
    for a, b in (cons.get("mirrors") or []):
        ra, rb = lay.find(a), lay.find(b)
        xl.append(("구조", "%s = %d행 소계" % (a, rb),
                   "=%s%d" % (CJ, ra), "=%s%d" % (CJ, rb), ""))
    for c in (cons.get("cross_checks") or []):
        xl.append(("대사", c.get("name") or "",
                   c["a"] if str(c["a"]).startswith("=") else "=" + c["a"],
                   c["b"] if str(c["b"]).startswith("=") else "=" + c["b"],
                   c.get("note", "")))
    for kind, name, a, b, meaning in xl:
        v += 1
        put(v, 1, kind)
        put(v, 2, name)
        put(v, 3, a, num=True)
        put(v, 4, b, num=True)
        put(v, 5, "=C%d-D%d" % (v, v), num=True)
        put(v, 6, '=IF(ABS(E%d)<0.5,"OK","차이")' % v, bold=True)
        put(v, 7, None)
        put(v, 8, meaning, wrap=True)

    notes = cons.get("notes") or []
    if notes:
        v += 2
        put(v, 1, "■ 판단·자료 대기 (조정에 넣지 않았다)", bold=True,
            fill=NOTE, sz=10)
        for c in range(2, 9):
            put(v, c, None, fill=NOTE)
        for t in notes:
            v += 1
            put(v, 1, t, wrap=True, fill=NOTE)
            ws.row_dimensions[v].height = 30

    if r18 is not None:
        write_1118(wb, r18, sheet, CJ, cons.get("entity") or "")
        W("\n    '%s' 시트를 붙였다. 연결 열을 수식으로 참조한다\n" % SHEET_1118)
    wb.properties.creator = "현금흐름표 작성키트"
    wb.properties.lastModifiedBy = None
    wb.save(out)
    try:
        sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "engine"))
        from cf_common import scrub_docprops
        scrub_docprops(out)
    except Exception:
        pass
    W("\n[6] 저장: %s\n" % out)
    W("    조정 열은 수식이다. 엑셀에서 열면 계산된 값이 보인다\n")

    # openpyxl 은 저장할 때 계산해 둔 값을 전부 버린다. 보통은 엑셀이 열면서
    # 다시 계산하므로 문제가 없지만, **다른 워크북을 가리키는 칸**은 그 파일이
    # 옆에 없으면 다시 계산되지 않는다. 값도 없고 계산도 못 하니 0 이 되고,
    # 그 칸에 매달린 회사 수식이 통째로 틀린 답을 낸다. 조용히 넘어가면 안 된다.
    ext = []
    for wsx in wb.worksheets:
        for row_ in wsx.iter_rows():
            for c_ in row_:
                v_ = c_.value
                if (isinstance(v_, str) and v_.startswith("=")
                        and re.search(r"\[\d+\]", v_)):
                    ext.append("%s!%s" % (wsx.title, c_.coordinate))
    if ext:
        W("\n    !! 이 파일에는 다른 워크북을 가리키는 칸이 %d개 있다\n" % len(ext))
        W("       %s%s\n" % (", ".join(ext[:8]), " ..." if len(ext) > 8 else ""))
        W("       저장하면서 그 칸의 계산해 둔 값이 사라졌다. 엑셀에서 열 때\n"
          "       원본이 참조하던 워크북이 같이 있어야 값이 돌아온다.\n"
          "       검산할 때는 회사 원본을 --cache-from 으로 준다:\n")
        W("       python cf_recalc.py --xlsx \"%s\" --cache-from \"%s\"\n"
          % (os.path.basename(out), os.path.basename(xlsx)))
    return 0


def main():
    ap = argparse.ArgumentParser(
        description="연결정산표의 연결조정 열을 채워 연결현금흐름표를 완성한다")
    ap.add_argument("--xlsx", required=True, help="회사 연결정산표")
    ap.add_argument("--out", help="산출 파일. 원본은 건드리지 않는다")
    ap.add_argument("--cons", required=True, help="cons.json")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--basis",
                    help="작성 기준 kifrs | kifrs1118 | kgaap. kifrs1118 이면 연결 열을 제1118호로 "
                         "다시 묶어 '%s' 시트를 붙인다. 없으면 cons.json 의 '기준'" % SHEET_1118)
    ap.add_argument("--ifrs1118", action="store_true", help="--basis kifrs1118 의 옛 이름")
    a = ap.parse_args()
    if not a.dry_run and not a.out:
        raise Fail("--out 이 필요하다 (원본을 덮어쓰지 않는다)")
    if a.out and os.path.abspath(a.out) == os.path.abspath(a.xlsx):
        raise Fail("--out 이 원본과 같다. 원본은 절대 건드리지 않는다")
    with io.open(a.cons, encoding="utf-8") as f:
        cons = json.load(f)
    from cf_1118 import norm_basis, BASES, BASIS_LABEL
    if a.basis and norm_basis(a.basis) is None:
        raise Fail("--basis '%s' 를 모른다. %s 중 하나다" % (a.basis, " | ".join(BASES)))
    if a.ifrs1118 and a.basis and norm_basis(a.basis) != "kifrs1118":
        raise Fail("--ifrs1118 과 --basis %s 가 서로 다르다" % a.basis)
    basis = (norm_basis(a.basis) or ("kifrs1118" if a.ifrs1118 else None)
             or norm_basis(cons.get("기준")))
    if basis:
        W("[0] 작성 기준: %s  (%s)\n" % (BASIS_LABEL[basis], basis))
    return run(a.xlsx, a.out, cons, a.dry_run, basis=basis)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Fail as e:
        W("\n실패: %s\n" % e)
        sys.exit(1)
