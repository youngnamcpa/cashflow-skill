# -*- coding: utf-8 -*-
"""분개장에서 현금을 전표 단위로 따라간다 — 직접법 현금흐름표와 선입력 초안.

왜 필요한가
    정산표(간접법)는 잔액 증감에서 현금흐름을 거꾸로 찾는다. 분개장은 현금이 실제로
    움직인 전표를 그대로 갖고 있다. **두 원천이 같은 현금에 도달해야** 분류가 맞다고
    말할 수 있다. 간접법 안에서만 맞춰 보면 분류가 틀려도 합계는 늘 맞는다.

    그리고 선입력의 상당 부분은 사실 분개장에 있다. 미지급금 중 유형자산 취득분,
    미지급비용 중 미지급이자, 감가상각비의 제조원가 산입분, 리스 원금과 이자는
    전표를 따라가면 나온다. 사람이 명세서에서 뽑던 값을 초안으로 먼저 낸다.
    확정은 여전히 사람이 한다.

무엇을 하는가
    [1] 현금 귀속 — 현금이 든 전표마다 현금을 상대 줄에 붙인다. 같은 전표 안의
        비현금 줄(취득 미지급금·감가상각누계액·원가 대체·예수금)이 먼저 제 짝을 찾아
        그만큼을 뺀다. 금액 비율로 나누지 않는다. 기계장치 682 를 현금 546 과 미지급금
        136 으로 사면 기계장치에 546 이 붙고 부가세는 제 몫을 그대로 받는다.
    [2] 경유 계정 추적 — 미지급금·미지급비용·미수금·미수수익·선급금·선수금은 상대계정만
        으로 활동을 모른다. 거래처마다 잔액 층(전기말 명세서, 당기 발생)을 쌓고, 현금
        결제가 먼저 생긴 층부터 지우며 그 층의 성격을 이어받는다. 선급금처럼 현금이 먼저
        나간 것은 나중에 대체되는 전표에서 성격이 정해진다.
    [3] 직접법 — 귀속된 현금 조각을 활동·표시항목으로 모은다. 조각 한 줄이 분개장 한 줄
        (또는 그 한 줄의 일부)이라, 현금흐름표 숫자 하나를 전표까지 따라 내려갈 수 있다.
    [4] 선입력 초안 — 활동 혼합 계정의 성격별 잔액, 감가상각비 배분, 리스, 차입금 총액,
        비현금거래 후보, 이자·배당·법인세 현금. cf_alloc 의 inputs 로 옮기기 전에 확인한다.

실행
    python cf_journal.py --journal 분개장.xlsx --schedule 전기말명세서.xlsx \
                         --out 분개장추적.xlsx --json 분개장추적.json
    python cf_journal.py --map cf_map.json --out 분개장추적.xlsx   (cf_map 의 journal 블록)
    해외 종속기업이면 --rates 9.92,10,10 (기초·평균·기말 환율). 표시통화로 환산하고
    현금및현금성자산의 환율변동효과까지 낸다 (제1007호 26·27·28).

cf_map.json 의 journal 블록

    "journal": {
      "file": "분개장.xlsx",            필수. 머리글(전표번호·일자·계정과목·차변·대변·거래처·적요)을
      "sheet": "분개장",                찾아 읽는다. 열 번호를 주면(col_account 등) 그것을 쓴다
      "schedule": "전기말명세서.xlsx",  선택. 경유 계정의 거래처별 전기말 잔액 (성격 열이 있으면 쓴다)
      "rates": {"open": 9.92, "avg": 10, "close": 10},   선택. 해외 종속기업
      "gate": "fail"                    선택. 직접법·간접법 활동 합계가 다르면 검증 실패(기본)
    }

판단의 우선순위는 명시 > 전표 > 문구 > 기본값이다. 기본값으로 정한 조각은 전부 확인 목록에
올린다. **이 도구가 낸 성격은 초안이다.** 최종 판단과 책임은 이용하는 회계사에게 있다.
"""
from __future__ import unicode_literals

import argparse
import datetime
import io
import json
import os
import re
import sys
import warnings
from collections import OrderedDict, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
for _p in (HERE, os.path.join(HERE, "engine")):
    if _p not in sys.path:
        sys.path.insert(0, _p)
from cf_common import load_account_map, norm_account, to_num  # noqa: E402

warnings.filterwarnings("ignore")
EPS = 0.5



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

def _utf8():
    enc = (getattr(sys.stdout, "encoding", "") or "").lower().replace("-", "")
    if enc != "utf8":
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


# ────────────────────────────────────────────── 이름 규칙
# 이 키트의 판단 기준(ch/02·03, 책 3~5장)을 이름으로 옮긴 것이다. 규칙에 없는 이름은
# 기본값으로 가고, 기본값으로 간 조각은 확인 목록에 오른다.
TRACKED = ("미지급금", "미지급비용", "미수금", "미수수익", "선급금", "선수금",
           "가지급금", "가수금", "미결산")
TRACKED_ASSET = ("미수금", "미수수익", "선급금", "가지급금", "미결산")
CONTRA = ("누계액", "충당금", "현재가치할인차금", "현할차", "할인발행차금")
VAT = ("부가가치세", "부가세")
DISPOSAL = ("처분이익", "처분손실", "처분손익", "매각이익", "매각손실", "폐기손실", "폐기이익")
FXPL = ("외환차익", "외환차손", "외화환산이익", "외화환산손실")
INT_IN = ("이자수익",)
INT_OUT = ("이자비용", "리스이자")
DIV_IN = ("배당금수익", "배당수익")
TAX_BS = ("미지급법인세", "당기법인세", "선납세금", "선급법인세")
EMPLOYEE = ("급여", "상여", "퇴직", "복리후생", "잡급", "수당", "확정급여", "사외적립")
CUSTOMER = ("매출채권", "외상매출금", "받을어음", "계약자산", "선수금", "계약부채", "선수수익",
            "반품", "환불")
BORROW = ("차입금", "사채", "유동성장기부채")
LEASE = ("리스부채",)
INVEST_HINT = ("유형자산", "토지", "건물", "구축물", "기계", "차량", "비품", "공구", "시설",
               "건설중", "무형자산", "산업재산권", "특허", "소프트웨어", "개발비", "회원권",
               "사용권자산", "예금", "금융상품", "대여금", "보증금", "투자", "주식", "증권",
               "금융자산")
# 적요·명세서 문구에서 성격을 짐작하는 낱말. 바로 뒤에 '외'·'제외'가 오면 없는 것으로 본다
# (「이자 외」는 이자가 아니다).
KEYWORDS = (("이자", ("이자",)),
            ("배당", ("배당",)),
            ("법인세", ("법인세",)),
            ("투자", ("고정자산", "유형자산", "무형자산", "설비", "기계", "건물", "토지",
                      "차량", "비품", "공사", "건설")),
            ("재무", ("차입", "대출", "사채")))
NEGATION = re.compile(r"^\s*(외|제외|이외|아닌|아님)")

L_CUST = "고객으로부터 유입된 현금"
L_SUPP = "공급자에 대한 현금유출"
L_EMP = "종업원에 대한 현금유출"
L_VAT = "부가가치세 현금흐름"
L_OTHER = "그 밖의 영업활동 현금흐름"
L_INT_IN, L_INT_OUT = "이자의 수취", "이자의 지급"
L_DIV_IN, L_DIV_OUT = "배당금의 수취", "배당금의 지급"
L_TAX = "법인세의 납부"
OP_ORDER = (L_CUST, L_SUPP, L_EMP, L_VAT, L_OTHER, L_INT_IN, L_INT_OUT, L_DIV_IN, L_TAX)
NON_OP = ("투자", "재무", "이자", "배당", "법인세")

# 이자·배당·법인세를 어느 활동에 두나. 회계정책(inputs)이 있으면 그것이 이긴다.
POLICY = {
    "ifrs": {"int_in": "영업", "int_out": "영업", "div_in": "영업", "div_out": "재무",
             "tax": "영업"},
    "kgaap": {"int_in": "영업", "int_out": "영업", "div_in": "영업", "div_out": "재무",
              "tax": "영업"},
    # 제1118호가 고친 제1007호. 주된 사업활동이 금융·투자가 아닌 기업
    "ifrs1118": {"int_in": "투자", "int_out": "재무", "div_in": "투자", "div_out": "재무",
                 "tax": "영업"},
}
SWAP_INV = (("취득", "처분"), ("대여", "회수"), ("증가", "감소"), ("납입", "반환"))
SWAP_FIN = (("증가", "상환"), ("발행", "상환"), ("차입", "상환"), ("유상증자", "유상감자"))


def keyword_nature(text):
    t = str(text or "")
    for nature, words in KEYWORDS:
        for w in words:
            for m in re.finditer(re.escape(w), t):
                if NEGATION.match(t[m.end():m.end() + 4]):
                    continue
                return nature, w
    return None, None


def party_key(p):
    s = str(p or "")
    s = re.sub(r"\(.*?\)|（.*?）", "", s)
    s = re.sub(r"주식회사|㈜|\(주\)|\s+", "", s)
    return s.strip().lower()


def _date(v):
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, datetime.date):
        return v.isoformat()
    s = str(v or "").strip()
    m = re.match(r"^(\d{4})[-./](\d{1,2})[-./](\d{1,2})", s)
    if m:
        return "%s-%02d-%02d" % (m.group(1), int(m.group(2)), int(m.group(3)))
    return s


def _hn(v):
    return re.sub(r"[\s_\-\.·()]", "", str(v or "")).lower()


# ────────────────────────────────────────────── 읽기
FIELDS = OrderedDict([
    ("voucher", ("전표번호", "전표no", "전표", "번호")),
    ("date", ("전표일자", "일자", "날짜", "거래일자", "회계일자")),
    ("code", ("계정코드", "코드")),
    ("account", ("계정과목", "계정명", "계정")),
    ("debit", ("차변", "차변금액")),
    ("credit", ("대변", "대변금액")),
    ("party", ("거래처", "거래처명")),
    ("memo", ("적요", "내용", "비고")),
])


def _field_ok(field, cell):
    if field == "account" and "코드" in cell:
        return False
    if field == "voucher" and ("일자" in cell or "구분" in cell):
        return False
    if field in ("debit", "credit") and ("잔액" in cell or "계정" in cell):
        return False
    return True


def find_header(rows):
    """위에서 15줄 안에 계정·차변·대변이 함께 있는 줄을 머리글로 본다."""
    for i, row in enumerate(rows[:15]):
        cells = [_hn(v) for v in row]
        if sum(1 for c in cells if c) < 3:
            continue
        if not (any("계정" in c for c in cells)
                and any(("차변" in c or "대변" in c) for c in cells)):
            continue
        cols = {}
        for f, aliases in FIELDS.items():
            idx = next((j for a in aliases for j, c in enumerate(cells)
                        if c == a and j not in cols.values()), None)
            if idx is None:
                idx = next((j for a in aliases for j, c in enumerate(cells)
                            if len(a) >= 2 and a in c and _field_ok(f, c)
                            and j not in cols.values()), None)
            if idx is not None:
                cols[f] = idx
        return i, cols
    return None, {}


def _table(ws, keys_needed):
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    for i, row in enumerate(rows[:12]):
        cells = [_hn(v) for v in row]
        if sum(1 for c in cells if c) < 2:
            continue
        if all(any(k in c for c in cells) for k in keys_needed):
            return i, cells, rows
    return None, None, rows


def read_chart(wb):
    """계정과목표 시트가 있으면 계정 → 구분(자산·부채·자본·수익·비용), 계정 → 재무제표 표시계정."""
    KIND = {"자산": "asset", "부채": "liability", "자본": "equity", "수익": "revenue",
            "비용": "expense"}
    out, disp = {}, {}
    for sh in wb.sheetnames:
        if "계정과목표" not in sh:
            continue
        i, cells, rows = _table(wb[sh], ("계정과목", "구분"))
        if i is None:
            continue
        ca = next(j for j, c in enumerate(cells) if c == "계정과목" or "계정과목" in c)
        ck = next(j for j, c in enumerate(cells) if c == "구분")
        cd = next((j for j, c in enumerate(cells) if "표시" in c), None)
        for r in rows[i + 1:]:
            a = norm_account(r[ca] if ca < len(r) else None)
            k = KIND.get(str(r[ck] if ck < len(r) else "").strip())
            if a and k:
                out[a] = k
            if a and cd is not None and cd < len(r) and r[cd]:
                disp[a] = norm_account(r[cd])
    return out, disp


def read_opening(wb):
    """전기이월 시트가 있으면 계정 → 전기말 잔액 (자연 부호, 반대계정은 음수)."""
    out = {}
    for sh in wb.sheetnames:
        if "전기이월" not in sh:
            continue
        i, cells, rows = _table(wb[sh], ("계정과목",))
        if i is None:
            continue
        ca = next(j for j, c in enumerate(cells) if "계정과목" in c)
        cb = next((j for j, c in enumerate(cells) if "잔액" in c or "금액" in c), None)
        if cb is None:
            continue
        for r in rows[i + 1:]:
            a = norm_account(r[ca] if ca < len(r) else None)
            if a:
                out[a] = to_num(r[cb] if cb < len(r) else None)
    return out


def read_journal(path, sheet=None, spec=None):
    from openpyxl import load_workbook
    if not os.path.exists(path):
        raise SystemExit("분개장을 찾지 못했다: %s" % path)
    if os.path.splitext(path)[1].lower() == ".xls":
        raise SystemExit("xls 는 못 읽는다. 엑셀에서 xlsx 로 저장한 뒤 다시 한다: %s" % path)
    wb = load_workbook(path, read_only=True, data_only=True)
    sh = sheet or next((s for s in wb.sheetnames if "분개장" in s), wb.sheetnames[0])
    if sh not in wb.sheetnames:
        raise SystemExit("분개장에 '%s' 시트가 없다. 있는 시트: %s" % (sh, ", ".join(wb.sheetnames[:8])))
    rows = [list(r) for r in wb[sh].iter_rows(values_only=True)]
    spec = spec or {}
    if spec.get("col_account") is not None:
        cols = {"account": spec["col_account"], "debit": spec["col_debit"],
                "credit": spec["col_credit"]}
        cv = spec.get("col_voucher")
        cols["voucher"] = cv[0] if isinstance(cv, list) else cv
        for f in ("date", "party", "memo", "code"):
            if spec.get("col_%s" % f) is not None:
                cols[f] = spec["col_%s" % f]
        first = int(spec.get("first_row", 2)) - 1
    else:
        hi, cols = find_header(rows)
        if hi is None or "account" not in cols or "voucher" not in cols:
            raise SystemExit("분개장 머리글(전표번호·계정과목·차변·대변)을 찾지 못했다: %s" % path)
        first = hi + 1

    def cell(r, f):
        j = cols.get(f)
        return r[j] if (j is not None and j < len(r)) else None

    vouchers = OrderedDict()
    for i, r in enumerate(rows[first:], start=first + 1):
        acc = norm_account(cell(r, "account"))
        if not acc:
            continue
        dr, cr = to_num(cell(r, "debit")), to_num(cell(r, "credit"))
        if abs(dr) < EPS and abs(cr) < EPS:
            continue
        no = cell(r, "voucher")
        if no is None or str(no).strip() == "":
            continue
        d = _date(cell(r, "date"))
        key = (d, str(no).strip())
        v = vouchers.setdefault(key, {"id": str(no).strip(), "date": d, "lines": []})
        v["lines"].append({"row": i, "account": acc, "code": cell(r, "code"),
                           "dr": dr, "cr": cr, "party": str(cell(r, "party") or "").strip(),
                           "memo": str(cell(r, "memo") or "").strip()})
    (chart, display), opening = read_chart(wb), read_opening(wb)
    return list(vouchers.values()), chart, opening, {"file": path, "sheet": sh, "display": display}


def read_schedule(path):
    """전기말 명세서. 시트마다 계정과목·거래처(내역)·금액 표를 찾는다.

    계정과목 칸이 비면 윗줄 계정을 잇는다. 소계·합계 줄은 버린다. 성격(또는 활동) 열이
    있으면 그 값을 명시 성격으로 쓴다.
    """
    from openpyxl import load_workbook
    if not path:
        return []
    if not os.path.exists(path):
        raise SystemExit("명세서를 찾지 못했다: %s" % path)
    wb = load_workbook(path, read_only=True, data_only=True)
    out = []
    for sh in wb.sheetnames:
        rows = [list(r) for r in wb[sh].iter_rows(values_only=True)]
        hi = None
        for i, row in enumerate(rows[:12]):
            cells = [_hn(v) for v in row]
            if sum(1 for c in cells if c) < 3:
                continue
            ia = next((j for j, c in enumerate(cells) if "계정" in c), None)
            im = next((j for j, c in enumerate(cells) if ("금액" in c or "잔액" in c) and j != ia), None)
            if ia is not None and im is not None:
                hi = i
                break
        if hi is None:
            continue
        cells = [_hn(v) for v in rows[hi]]
        ca = next(j for j, c in enumerate(cells) if "계정" in c)
        cp = next((j for j, c in enumerate(cells) if "거래처" in c or "내역" in c), None)
        cm = next(j for j, c in enumerate(cells) if ("금액" in c or "잔액" in c) and j != ca)
        cn = next((j for j, c in enumerate(cells) if "성격" in c or c == "활동"), None)
        cb = next((j for j, c in enumerate(cells) if "비고" in c or "적요" in c), None)
        cur = None
        for r in rows[hi + 1:]:
            a = norm_account(r[ca] if ca < len(r) else None)
            if a:
                cur = a
            get = lambda j: (r[j] if (j is not None and j < len(r)) else None)
            party = str(get(cp) or "").strip()
            if not cur or "소계" in party or "합계" in party or "소계" in (a or "") or "합계" in (a or ""):
                continue
            amt = to_num(get(cm))
            if abs(amt) < EPS:
                continue
            nat = str(get(cn) or "").strip() or None
            note = str(get(cb) or "").strip()
            out.append({"account": cur, "party": party, "amount": amt, "nature": nat,
                        "note": note, "source": "%s!%s" % (sh, cur)})
    return out


# ────────────────────────────────────────────── 분류 문맥
class Context(object):
    def __init__(self, amap=None, chart=None, sides=None, cash_accounts=None, basis="ifrs",
                 policy_text=None):
        self.amap = amap or load_account_map()
        self.rules = sorted(self.amap["rules"], key=lambda x: len(x["pattern"]), reverse=True)
        self._pat = [(norm_account(r["pattern"]), r) for r in self.rules]
        self._rule, self._kind = {}, {}
        self.chart = chart or {}
        self.sides = sides or {}
        self.cash_names = [norm_account(x) for x in (cash_accounts or []) if norm_account(x)]
        b = str(basis or "ifrs").lower().replace("-", "")
        self.basis = "ifrs1118" if "1118" in b else ("kgaap" if b in ("kgaap", "gaap") else "ifrs")
        self.policy = dict(POLICY[self.basis])
        if policy_text and self.basis != "ifrs1118":
            for key, lab in (("int_in", "이자의 수취"), ("int_out", "이자의 지급"),
                             ("div_in", "배당금의 수취"), ("div_out", "배당금의 지급"),
                             ("tax", "법인세의 납부")):
                t = str(policy_text.get(lab) or "")
                for act in ("영업", "투자", "재무"):
                    if act in t:
                        self.policy[key] = act
                        break
        self._role = {}

    def rule_of(self, acc):
        a = norm_account(acc)
        if a not in self._rule:
            self._rule[a] = next((r for pat, r in self._pat if pat in a), None)
        return self._rule[a]

    def is_cash(self, acc):
        a = norm_account(acc)
        if self.cash_names:
            return any(c in a for c in self.cash_names)
        ca = self.amap["cash_accounts"]
        if any(norm_account(x) in a for x in ca["exclude"]):
            return False
        return any(norm_account(x) in a for x in sorted(ca["include"], key=len, reverse=True))

    def kind(self, acc):
        if acc not in self._kind:
            self._kind[acc] = self._kind_of(acc)
        return self._kind[acc]

    def _kind_of(self, acc):
        if acc in self.chart:
            return self.chart[acc]
        if acc in self.sides:
            return self.sides[acc]
        r = self.rule_of(acc)
        if r and r.get("type") == "bs" and r.get("side"):
            return r["side"]
        bs_like = acc.startswith(("선급", "미지급", "선수", "미수", "예수", "가지급", "가수", "이연")) \
            or any(w in acc for w in ("충당", "누계", "잉여금", "자본", "부채", "자산"))
        if not bs_like:
            if re.search(r"(비용|손실|차손|원가|상각비|급여|상여|료|비|세금과공과|기부금)$", acc):
                return "expense"
            if re.search(r"(매출|수익|이익|차익)", acc) and "원가" not in acc:
                return "revenue"
        if r and r.get("side"):
            return r["side"]
        if acc.startswith("미지급") or acc.startswith("선수") or acc.startswith("예수") \
                or any(b in acc for b in BORROW + LEASE) or "부채" in acc:
            return "liability"
        return "asset"

    def role(self, acc):
        if acc in self._role:
            return self._role[acc]
        k = self.kind(acc)
        if self.is_cash(acc):
            r = "cash"
        elif any(t in acc for t in TRACKED):
            r = "tracked"
        elif any(v in acc for v in VAT):
            r = "vat"
        elif "예수금" in acc:
            r = "withhold"
        elif k in ("revenue", "expense"):
            if any(d in acc for d in DISPOSAL):
                r = "disposal"
            elif any(f in acc for f in FXPL):
                r = "fx"
            elif any(x in acc for x in INT_IN):
                r = "int_in"
            elif any(x in acc for x in INT_OUT):
                r = "int_out"
            elif any(x in acc for x in DIV_IN):
                r = "div_in"
            elif "법인세" in acc:
                r = "tax"
            else:
                r = "rev" if k == "revenue" else "exp"
        elif any(c in acc for c in CONTRA):
            r = "contra"
        elif any(t in acc for t in TAX_BS):
            r = "tax"
        elif any(l in acc for l in LEASE):
            r = "lease"
        elif any(b in acc for b in BORROW):
            r = "borrow"
        else:
            rule = self.rule_of(acc)
            g = (rule or {}).get("primary", {}).get("g")
            if k == "equity":
                r = "retained" if (g == "NI" or acc.endswith("이익잉여금") or acc == "이익잉여금") \
                    else ("finance" if g in ("FIN_IN", "FIN_OUT") else "equity_other")
            elif g in ("INV_OUT", "INV_IN") or (k == "asset" and any(h in acc for h in INVEST_HINT)):
                r = "invest"
            elif g in ("FIN_OUT", "FIN_IN"):
                r = "finance"
            else:
                r = "operating"
        self._role[acc] = r
        return r

    def tracked_is_asset(self, acc):
        return any(t in acc for t in TRACKED_ASSET)

    def op_line(self, acc, role):
        if role == "vat":
            return L_VAT
        if role == "withhold" or any(e in acc for e in EMPLOYEE):
            return L_EMP
        if role == "rev":
            return L_CUST if "매출" in acc else L_OTHER
        if any(c in acc for c in CUSTOMER):
            return L_CUST
        if role in ("fx", "contra", "disposal", "retained", "equity_other"):
            return L_OTHER
        if role == "exp" and any(x in acc for x in ("잡손실", "기부금", "세금과공과")):
            return L_OTHER
        return L_SUPP

    def inv_fin_tag(self, acc, role, direction):
        """투자·재무 표시항목. 사전의 주 태그에서 방향(유입·유출)에 맞는 짝을 고른다."""
        rule = self.rule_of(acc)
        prim = (rule or {}).get("primary") or {}
        g, tag = prim.get("g"), prim.get("t")
        if role == "invest":
            if not (g in ("INV_OUT", "INV_IN") and tag):
                tag = ("무형자산의 취득" if any(x in acc for x in ("무형", "산업재산권", "특허", "소프트웨어",
                                                                    "개발비", "회원권"))
                       else "단기금융상품의 취득" if any(x in acc for x in ("예금", "금융상품"))
                       else "장기대여금의 대여" if "대여금" in acc
                       else "기타비유동금융자산의 취득" if "보증금" in acc
                       else "유형자산의 취득")
            pairs, out_first = SWAP_INV, True        # (유출, 유입)
        else:
            if not (g in ("FIN_OUT", "FIN_IN") and tag):
                tag = ("리스부채의 상환" if role == "lease"
                       else "장기차입금의 증가" if "장기" in acc else "단기차입금의 증가")
            pairs, out_first = SWAP_FIN, False       # (유입, 유출)
        head, sep, verb = tag.rpartition("의 ")
        if not sep:
            head, verb = "", tag
        for a, b in pairs:
            if verb in (a, b):
                outflow, inflow = (a, b) if out_first else (b, a)
                return head + sep + (outflow if direction < 0 else inflow)
        return tag

    def dir_activity(self, key):
        return self.policy[key]


def _group(activity, direction, is_dir=False):
    if activity == "영업":
        return "DIR" if is_dir else "WC"
    if activity == "투자":
        return "INV_IN" if direction > 0 else "INV_OUT"
    return "FIN_IN" if direction > 0 else "FIN_OUT"


# ────────────────────────────────────────────── [1] 현금 귀속
def _affinity(s_line, o_line, ctx):
    """같은 편 비현금 줄이 반대편 어느 줄과 짝인가. 높을수록 먼저."""
    sr, orr = ctx.role(s_line["account"]), ctx.role(o_line["account"])
    sa, oa = s_line["account"], o_line["account"]
    if sr == "contra":
        if orr == "invest" and _family(sa, oa):
            return 9
        return 6 if orr == "invest" else 2
    if sr == "disposal":
        return 8 if orr == "invest" else 1
    if sr == "tracked":
        if orr == "invest":
            return 7
        if orr in ("exp", "operating", "rev"):
            return 4
        return 1 if orr == "vat" else 2
    if sr == "withhold":
        return 7 if any(e in oa for e in EMPLOYEE) else (3 if orr == "exp" else 1)
    if sr == "vat":
        return 5 if orr == "vat" else 1
    if sr == "fx":
        return 5 if orr not in ("vat", "fx") else 1
    if sr in ("borrow", "lease") and orr in ("borrow", "lease") and _family(sa, oa):
        return 8
    if sr == "invest" and orr == "invest":
        return 6
    return 3


def _family(a, b):
    """이름이 같은 계열인가. 누계액(기계장치) ↔ 기계장치, 장기차입금 ↔ 유동성장기차입금."""
    core = lambda s: re.sub(r"감가상각누계액|손상차손누계액|상각누계액|현재가치할인차금|유동성|\(|\)|_|유동|비유동",
                            "", s)
    ca, cb = core(a), core(b)
    return bool(ca and cb and (ca in cb or cb in ca))


def attribute(voucher, ctx, flags):
    """현금 전표 하나의 현금을 반대편 줄에 붙인다. (조각 목록, 짝 목록)."""
    lines = voucher["lines"]
    for l in lines:
        l["s"] = l["dr"] - l["cr"]
    C = sum(l["s"] for l in lines if ctx.role(l["account"]) == "cash")
    others = [l for l in lines if ctx.role(l["account"]) != "cash"]
    if abs(C) < EPS:
        return 0.0, [], _pair_noncash(others, ctx)
    sign = 1 if C > 0 else -1
    O = [l for l in others if l["s"] * sign < 0]
    S = [l for l in others if l["s"] * sign > 0]
    rem = OrderedDict((id(l), abs(l["s"])) for l in O)
    pairs = []
    order = {"contra": 0, "disposal": 1, "tracked": 2, "withhold": 3, "fx": 4}
    for sl in sorted(S, key=lambda x: (order.get(ctx.role(x["account"]), 9), -abs(x["s"]))):
        need = abs(sl["s"])
        for ol in sorted(O, key=lambda o: (-_affinity(sl, o, ctx), -rem[id(o)])):
            take = min(need, rem[id(ol)])
            if take < EPS:
                continue
            rem[id(ol)] -= take
            need -= take
            pairs.append((sl, ol, take))
            if need < EPS:
                break
        if need >= EPS:
            flags.append({"kind": "짝 부족", "voucher": voucher["id"], "date": voucher["date"],
                          "amount": need,
                          "note": "%s 의 짝을 반대편에서 다 찾지 못했다. 전표 모양을 확인한다"
                                  % sl["account"]})
    total = sum(rem.values())
    if abs(total - abs(C)) > EPS and total > EPS:
        flags.append({"kind": "귀속 비율 조정", "voucher": voucher["id"], "date": voucher["date"],
                      "amount": total - abs(C),
                      "note": "짝을 뺀 나머지(%s)가 현금(%s)과 달라 비율로 맞췄다"
                              % ("{:,.0f}".format(total), "{:,.0f}".format(abs(C)))})
        k = abs(C) / total
        for key in rem:
            rem[key] *= k
    pieces = [{"line": l, "amount": sign * rem[id(l)]} for l in O if rem[id(l)] >= EPS]
    return C, pieces, pairs


def _pair_noncash(lines, ctx):
    """현금이 없는 전표의 차변·대변 짝. 비현금거래·원천·감가상각 근거로 쓴다."""
    D = [l for l in lines if l["s"] > 0]
    Cr = [l for l in lines if l["s"] < 0]
    rem = OrderedDict((id(l), abs(l["s"])) for l in Cr)
    pairs = []
    for dl in sorted(D, key=lambda x: -abs(x["s"])):
        need = abs(dl["s"])
        for cl in sorted(Cr, key=lambda c: (-max(_affinity(dl, c, ctx), _affinity(c, dl, ctx)),
                                            -rem[id(c)])):
            take = min(need, rem[id(cl)])
            if take < EPS:
                continue
            rem[id(cl)] -= take
            need -= take
            pairs.append((dl, cl, take))
            if need < EPS:
                break
    return pairs


# ────────────────────────────────────────────── [2] 경유 계정 추적
def nature_of_partner(acc, ctx):
    """원천 계정의 성격과 (간접법 쪽) 표시항목 힌트."""
    r = ctx.role(acc)
    if r == "invest":
        return "투자"
    if r in ("borrow", "lease", "finance"):
        return "재무"
    if r in ("int_in", "int_out"):
        return "이자"
    if r == "div_in":
        return "배당"
    if r == "tax":
        return "법인세"
    return "영업"


class Layer(object):
    __slots__ = ("party", "amount", "initial", "nature", "origin_acc", "origin", "conf", "basis",
                 "advance", "text", "opening")

    def __init__(self, party, amount, nature=None, origin_acc=None, origin="", conf="",
                 basis="", advance=None, text="", opening=False):
        self.party, self.amount, self.initial, self.nature = party, amount, amount, nature
        self.origin_acc, self.origin, self.conf, self.basis = origin_acc, origin, conf, basis
        self.advance, self.text, self.opening = advance, text, opening


def trace(vouchers_done, schedule, opening, ctx, flags):
    """경유 계정마다 잔액 층을 쌓고 지운다. 조각의 성격을 채우고 기초·기말 구성을 낸다."""
    tracked = OrderedDict()
    for v, C, pieces, pairs in vouchers_done:
        for l in v["lines"]:
            if ctx.role(l["account"]) == "tracked":
                tracked.setdefault(l["account"], True)
    for s in schedule:
        if ctx.role(s["account"]) == "tracked":
            tracked.setdefault(s["account"], True)

    # 같은 거래처의 당기 발생 원천 (전기말 층의 성격을 짐작할 때 쓴다)
    origin_by_party = defaultdict(lambda: defaultdict(float))

    def partners_of(line, pairs):
        out = []
        for a, b, amt in pairs:
            if a is line:
                out.append((b, amt))
            elif b is line:
                out.append((a, amt))
        return out

    for v, C, pieces, pairs in vouchers_done:
        for l in v["lines"]:
            acc = l["account"]
            if ctx.role(acc) != "tracked":
                continue
            inc = (l["s"] > 0) if ctx.tracked_is_asset(acc) else (l["s"] < 0)
            if not inc:
                continue
            for p, amt in partners_of(l, pairs):
                origin_by_party[(acc, party_key(l["party"]))][nature_of_partner(p["account"], ctx)] += amt

    def add_layer(res, acc, L):
        res[acc]["layers"].append(L)
        res[acc]["by_party"][L.party].append(L)

    result = OrderedDict()
    for acc in tracked:
        layers = []
        sched = [s for s in schedule if s["account"] == acc]
        for s in sched:
            nat = s.get("nature")
            nat = ({"영업활동": "영업", "투자활동": "투자", "재무활동": "재무", "이자성": "이자"}
                   .get(nat, nat)) if nat else None
            layers.append(Layer(party_key(s["party"]), abs(s["amount"]), nat, None,
                                "전기말 명세서 %s %s" % (acc, s["party"]),
                                "높음" if nat else "", "명세서 성격" if nat else "",
                                text="%s %s" % (s["party"], s.get("note") or ""), opening=True))
        ob = abs(opening.get(acc, 0.0)) if acc in opening else None
        if ob is not None:
            gap = ob - sum(x.amount for x in layers)
            if gap > EPS:
                layers.append(Layer("", gap, None, None, "전기말 잔액 중 명세서에 없는 부분",
                                    text="", opening=True))
                if sched:
                    flags.append({"kind": "명세서 부족", "account": acc, "amount": gap,
                                  "note": "전기말 잔액이 명세서 합계보다 크다. 차이는 거래처 모름으로 둔다"})
        result[acc] = {"layers": [], "by_party": defaultdict(list), "ptr": defaultdict(int),
                       "settled": defaultdict(float)}
        for L in layers:
            add_layer(result, acc, L)

    def resolve(layer, acc, memo=""):
        if layer.nature:
            return
        # 거래처가 비었으면 '같은 거래처'가 뜻이 없다. 문구와 기본값으로 간다
        dom = (origin_by_party.get((acc, layer.party)) or {}) if layer.party else {}
        tot = sum(dom.values())
        if tot > EPS:
            nat, amt = max(dom.items(), key=lambda kv: kv[1])
            if amt / tot >= 0.9:
                layer.nature, layer.conf = nat, "보통"
                layer.basis = "같은 거래처의 당기 발생 원천"
                return
        nat, w = keyword_nature(layer.text)
        if nat:
            layer.nature, layer.conf, layer.basis = nat, "보통", "명세서 문구 '%s'" % w
            return
        nat, w = keyword_nature(memo)
        if nat:
            layer.nature, layer.conf, layer.basis = nat, "낮음", "적요 '%s'" % w
            return
        layer.nature, layer.conf, layer.basis = "영업", "낮음", "기본값"

    def consume(acc, party, amount):
        """먼저 생긴 층부터 지운다. 같은 거래처 → 거래처 모름 → (그래도 모자라면) 거래처를
        가리지 않고 먼저 생긴 층. 셋째 경우는 (층, 금액, True) 로 돌려 신뢰를 낮춘다."""
        st = result[acc]
        taken = []
        need = amount
        for pk in ((party, "") if party else ("",)):
            lst = st["by_party"].get(pk) or []
            i = st["ptr"][pk]
            while need >= EPS and i < len(lst):
                L = lst[i]
                if L.amount >= EPS:
                    t = min(need, L.amount)
                    L.amount -= t
                    need -= t
                    taken.append((L, t, False))
                if L.amount < EPS:
                    i += 1
            st["ptr"][pk] = i
            if need < EPS:
                break
        if need >= EPS:
            got = 0.0
            for L in st["layers"]:
                if need < EPS:
                    break
                if L.amount < EPS:
                    continue
                t = min(need, L.amount)
                L.amount -= t
                need -= t
                got += t
                taken.append((L, t, True))
            if got >= EPS:
                flags.append({"kind": "거래처 불일치", "account": acc, "amount": got,
                              "note": "%s 거래처 '%s' 의 층이 없어 먼저 생긴 다른 거래처 층에서 지웠다. "
                                      "명세서와 분개장의 거래처 이름을 맞춘다" % (acc, party or "모름")})
        if need >= EPS:
            taken.append((Layer(party, 0.0, None, None, "잔액 층 없음"), need, False))
            flags.append({"kind": "잔액 층 없음", "account": acc, "amount": need,
                          "note": "%s 거래처 '%s' 의 결제가 기초·당기 발생보다 크다. 명세서를 확인한다"
                                  % (acc, party or "모름")})
        return taken

    def weak(L):
        """거래처가 안 맞아 빌려 온 층. 성격은 그대로, 신뢰만 낮춘다."""
        W = Layer(L.party, L.amount, L.nature, L.origin_acc, L.origin, "낮음",
                  "거래처가 맞는 층이 없어 먼저 생긴 층에서 — %s" % (L.basis or "원천"))
        W.initial = L.initial
        return W

    for v, C, pieces, pairs in vouchers_done:
        piece_of = {}
        for p in pieces:
            piece_of.setdefault(id(p["line"]), []).append(p)
        for l in v["lines"]:
            acc = l["account"]
            if acc not in result:
                continue
            pk = party_key(l["party"])
            inc = (l["s"] > 0) if ctx.tracked_is_asset(acc) else (l["s"] < 0)
            cash_pieces = piece_of.get(id(l), [])
            cash_amt = sum(abs(p["amount"]) for p in cash_pieces)
            noncash_amt = abs(l["s"]) - cash_amt
            prts = partners_of(l, pairs)
            if inc:
                if cash_amt >= EPS:                       # 현금 선급·선수 — 성격은 나중에 정해진다
                    L = Layer(pk, cash_amt, None, None, "전표 %s 현금" % v["id"],
                              advance=cash_pieces, text=l["memo"])
                    add_layer(result, acc, L)
                    for p in cash_pieces:
                        p["pending"] = L
                if noncash_amt >= EPS:
                    left = noncash_amt
                    for p, amt in prts:
                        t = min(left, amt)
                        if t < EPS:
                            continue
                        add_layer(result, acc,
                                  Layer(pk, t, nature_of_partner(p["account"], ctx), p["account"],
                                        "전표 %s %s" % (v["id"], p["account"]), "높음", "같은 전표의 원천 계정"))
                        left -= t
                    if left >= EPS:
                        nat, w = keyword_nature(l["memo"])
                        add_layer(result, acc,
                                  Layer(pk, left, nat, None, "전표 %s" % v["id"], "낮음" if nat else "",
                                        ("적요 '%s'" % w) if nat else "", text=l["memo"]))
            else:
                if cash_amt >= EPS:                       # 현금 결제·회수 — 층의 성격을 이어받는다
                    for p in cash_pieces:
                        parts = []
                        for L, t, borrowed in consume(acc, pk, abs(p["amount"])):
                            resolve(L, acc, l["memo"])
                            parts.append((weak(L) if borrowed else L, t))
                        p["layers"] = parts
                    result[acc]["settled"]["현금"] += cash_amt
                if noncash_amt >= EPS:                    # 대체 — 선급·선수의 성격이 여기서 정해진다
                    nat_here = None
                    oacc = None
                    if prts:
                        best = max(prts, key=lambda x: x[1])[0]
                        oacc = best["account"]
                        nat_here = nature_of_partner(oacc, ctx)
                    for L, t, borrowed in consume(acc, pk, noncash_amt):
                        if L.advance and not L.nature:
                            L.nature = nat_here or "영업"
                            L.origin_acc = oacc
                            L.conf = "높음" if nat_here else "낮음"
                            L.basis = ("대체 전표 %s 의 상대 계정 %s" % (v["id"], oacc)) if oacc else "기본값"
                    result[acc]["settled"]["비현금"] += noncash_amt

    # 끝까지 대체되지 않은 선급·선수, 소비되지 않은 기초 층의 성격을 정한다
    for acc, st in result.items():
        for L in st["layers"]:
            if not L.nature:
                if L.advance:
                    nat, w = keyword_nature(L.text)
                    L.nature, L.conf = (nat, "낮음") if nat else ("영업", "낮음")
                    L.basis = ("적요 '%s'" % w) if nat else "기본값 (기말까지 대체되지 않았다)"
                else:
                    resolve(L, acc)
        st["opening"] = _compose([L for L in st["layers"] if L.opening], use_initial=True)
    return result


def _compose(layers, use_initial=False):
    out = defaultdict(float)
    for L in layers:
        out[L.nature or "영업"] += L.initial if use_initial else L.amount
    return dict(out)


# ────────────────────────────────────────────── [3] 분류와 집계
def classify(v, piece, ctx, flags, principal=None):
    """조각 하나의 활동·표시항목·근거."""
    l = piece["line"]
    acc = l["account"]
    role = ctx.role(acc)
    direction = 1 if piece["amount"] > 0 else -1
    out = {"activity": None, "line": None, "group": None, "basis": "", "origin": "",
           "conf": "높음"}
    if role in ("disposal", "fx") and principal is not None:
        base = classify(v, {"line": principal, "amount": piece["amount"]}, ctx, flags)
        base["basis"] = "%s — 같은 전표의 %s 에 딸린 손익" % (base["basis"], principal["account"])
        return base
    if role in ("disposal",):
        out.update(activity="투자", line="유형자산의 처분" if direction > 0 else "유형자산의 취득",
                   basis="처분손익이 현금과 함께 나왔는데 자산 줄이 없다", conf="낮음")
    elif role in ("invest",):
        out.update(activity="투자", line=ctx.inv_fin_tag(acc, role, direction), basis="상대 계정")
    elif role in ("borrow", "lease", "finance"):
        out.update(activity="재무", line=ctx.inv_fin_tag(acc, role, direction), basis="상대 계정")
    elif role == "retained":
        out.update(activity=ctx.dir_activity("div_out"), line=L_DIV_OUT,
                   basis="이익잉여금을 상대로 한 현금. 배당으로 보았다", conf="보통")
    elif role == "equity_other":
        out.update(activity="재무", line="그 밖의 자본거래", basis="자본 계정을 상대로 한 현금", conf="낮음")
    elif role in ("int_in", "int_out", "div_in", "tax"):
        key = {"int_in": "int_in", "int_out": "int_out", "div_in": "div_in", "tax": "tax"}[role]
        if role == "tax" and direction > 0:
            lab = L_TAX
        else:
            lab = {"int_in": L_INT_IN, "int_out": L_INT_OUT, "div_in": L_DIV_IN, "tax": L_TAX}[key]
        out.update(activity=ctx.dir_activity(key), line=lab, basis="상대 계정", dir=True)
    elif role == "tracked":
        return None          # 추적 결과로 나중에 채운다
    else:
        out.update(activity="영업", line=ctx.op_line(acc, role), basis="상대 계정")
        if out["line"] == L_SUPP and ctx.kind(acc) == "asset" \
                and any(w in (l.get("memo") or "") for w in ("노무", "임금", "인건비", "급여")):
            out["conf"] = "보통"
            out["basis"] = "재고자산을 상대로 한 현금. 적요에 노무비가 보인다 — 종업원 몫을 가르면 직접법이 더 정확하다"
            flags.append({"kind": "직접법 구분", "voucher": v["id"], "date": v["date"], "account": acc,
                          "amount": piece["amount"],
                          "note": "제조원가 현금에 노무비가 섞였다. 공급자 줄에 두었다. 노무비 명세가 있으면 종업원 줄로 가른다"})
        if role == "fx" and "환산" in acc:
            # 외화예금을 기말환율로 다시 잰 것이다. 현금이 오간 것이 아니다 (제1007호 28)
            out.update(activity="환율", line="현금및현금성자산의 환율변동효과", conf="높음",
                       basis="현금성자산의 외화환산손익 — 현금흐름이 아니라 환율변동효과다")
            out["group"] = "FX"
            return out
        if role == "fx":
            out["basis"] = "외환차손익만 있는 현금 전표. 결제에서 확정된 손익이라 영업으로 둔다"
            out["conf"] = "보통"
    out["group"] = _group(out["activity"], direction, out.pop("dir", False)
                          and out["activity"] == "영업" and ctx.basis != "kgaap")
    return out


def classify_tracked(piece, layer, t, ctx):
    l = piece["line"]
    acc = l["account"]
    direction = 1 if piece["amount"] > 0 else -1
    nat = layer.nature or "영업"
    out = {"amount": direction * t, "conf": layer.conf or "낮음",
           "basis": "%s 층 (%s)" % (acc, layer.basis or "원천"), "origin": layer.origin}
    if nat == "투자":
        tag_acc = layer.origin_acc or ("유형자산" if not ctx.tracked_is_asset(acc) else "유형자산")
        out.update(activity="투자", line=ctx.inv_fin_tag(tag_acc, "invest", direction),
                   origin_acc=layer.origin_acc)
    elif nat == "재무":
        tag_acc = layer.origin_acc or "단기차입금"
        role = ctx.role(tag_acc) if layer.origin_acc else "borrow"
        out.update(activity="재무", line=ctx.inv_fin_tag(tag_acc, role if role in ("borrow", "lease", "finance")
                                                       else "borrow", direction),
                   origin_acc=layer.origin_acc)
    elif nat == "이자":
        key = "int_in" if direction > 0 else "int_out"
        out.update(activity=ctx.dir_activity(key), line=L_INT_IN if direction > 0 else L_INT_OUT, dir=True)
    elif nat == "배당":
        key = "div_in" if direction > 0 else "div_out"
        out.update(activity=ctx.dir_activity(key), line=L_DIV_IN if direction > 0 else L_DIV_OUT,
                   dir=direction > 0)
    elif nat == "법인세":
        out.update(activity=ctx.dir_activity("tax"), line=L_TAX, dir=True)
    else:
        if layer.origin_acc:
            line = ctx.op_line(layer.origin_acc, ctx.role(layer.origin_acc))
        elif "선급" in acc:
            line = L_SUPP
        elif "선수" in acc:
            line = L_CUST
        elif ctx.tracked_is_asset(acc) or "가수" in acc:
            line = L_OTHER
        else:
            line = L_SUPP
        out.update(activity="영업", line=line)
    out["group"] = _group(out["activity"], direction, out.pop("dir", False)
                          and out["activity"] == "영업" and ctx.basis != "kgaap")
    return out


def analyze(vouchers, ctx, schedule=None, opening=None, meta=None, rates=None):
    """분개장 한 벌을 분석한다. 결과 dict."""
    flags = []
    schedule = schedule or []
    opening = opening or {}
    done = []
    n_cash = 0
    for v in vouchers:
        d = sum(l["dr"] for l in v["lines"])
        c = sum(l["cr"] for l in v["lines"])
        if abs(d - c) > EPS:
            flags.append({"kind": "대차 불일치", "voucher": v["id"], "date": v["date"],
                          "amount": d - c, "note": "전표 대차가 맞지 않는다. 이 전표의 현금 귀속은 믿을 수 없다"})
        C, pieces, pairs = attribute(v, ctx, flags)
        if abs(C) >= EPS:
            n_cash += 1
        done.append((v, C, pieces, pairs))
    order = dict((id(v), i) for i, v in enumerate(vouchers))
    done.sort(key=lambda x: (x[0]["date"], order[id(x[0])]))

    tracking = trace(done, schedule, opening, ctx, flags)

    # 조각을 분류한다
    rows = []
    for v, C, pieces, pairs in done:
        principal = None
        cands = [p["line"] for p in pieces if ctx.role(p["line"]["account"]) not in ("disposal", "fx", "vat")]
        if cands:
            principal = max(cands, key=lambda l: abs(l["s"]))
        for p in pieces:
            l = p["line"]
            role = ctx.role(l["account"])
            base = {"voucher": v["id"], "date": v["date"], "row": l["row"], "account": l["account"],
                    "party": l["party"], "memo": l["memo"]}
            if role == "tracked" or (role in ("disposal", "fx") and principal is not None
                                     and ctx.role(principal["account"]) == "tracked"):
                parts = p.get("layers")
                if parts is None and p.get("pending") is not None:
                    parts = [(p["pending"], abs(p["amount"]))]
                if parts is None:           # 현금 조각이 추적 계정에 붙었는데 층 정보가 없다
                    parts = [(Layer("", 0.0, "영업", None, "", "낮음", "기본값"), abs(p["amount"]))]
                for L, t in parts:
                    c = classify_tracked(p, L, t, ctx)
                    rows.append(dict(base, **c))
                continue
            c = classify(v, p, ctx, flags, principal if role in ("disposal", "fx") else None)
            c["amount"] = p["amount"]
            rows.append(dict(base, **c))
    for r in rows:
        if r.get("conf") == "낮음":
            flags.append({"kind": "성격 확인", "voucher": r["voucher"], "date": r["date"],
                          "amount": r["amount"], "account": r["account"],
                          "note": "%s → %s / %s (%s)" % (r["account"], r["activity"], r["line"], r["basis"])})

    # 집계
    by = OrderedDict()
    for r in rows:
        k = (r["activity"], r["group"], r["line"])
        by[k] = by.get(k, 0.0) + r["amount"]
    totals = OrderedDict((a, 0.0) for a in ("영업", "투자", "재무"))
    for (act, g, lab), v in by.items():
        totals[act] = totals.get(act, 0.0) + v      # 외화예금 환산이 있으면 '환율'이 생긴다
    journal_change = sum(C for v, C, pieces, pairs in done)
    cash_open = sum(v for a, v in opening.items() if ctx.is_cash(a)) if opening else None

    res = {"meta": dict(meta or {}, vouchers=len(vouchers), cash_vouchers=n_cash,
                        lines=sum(len(v["lines"]) for v in vouchers), basis=ctx.basis,
                        policy=ctx.policy,
                        period=[min((v["date"] for v in vouchers), default=""),
                                max((v["date"] for v in vouchers), default="")]),
           "pieces": rows,
           "direct": [{"activity": a, "group": g, "line": lab, "amount": v}
                      for (a, g, lab), v in by.items()],
           "totals": dict(totals),
           "cash": {"opening": cash_open, "change": journal_change,
                    "closing": (cash_open + journal_change) if cash_open is not None else None},
           "tracking": _tracking_out(tracking),
           "draft": draft_inputs(done, rows, tracking, ctx),
           "flags": flags}
    res["totals"]["합계"] = sum(v for a, v in res["totals"].items() if a in ("영업", "투자", "재무", "환율"))
    if rates:
        res["translated"] = translate(res, rates)
    return res


def _tracking_out(tracking):
    out = OrderedDict()
    for acc, st in tracking.items():
        layers = st["layers"]
        closing = defaultdict(float)
        for L in layers:
            if L.amount >= EPS:
                closing[L.nature or "영업"] += L.amount
        out[acc] = {"opening": st.get("opening") or {},
                    "closing": dict(closing),
                    "settled": dict(st["settled"]),
                    "layers": [{"party": L.party, "remaining": L.amount, "nature": L.nature,
                                "origin": L.origin, "origin_account": L.origin_acc,
                                "confidence": L.conf, "basis": L.basis, "opening": L.opening}
                               for L in layers]}
    return out


# ────────────────────────────────────────────── [4] 선입력 초안
def draft_inputs(done, rows, tracking, ctx):
    out = OrderedDict()
    mixed = []
    detail = []
    for acc, st in tracking.items():
        op = st.get("opening") or {}
        cl = defaultdict(float)
        for L in st["layers"]:
            if L.amount >= EPS:
                cl[L.nature or "영업"] += L.amount
        non_op_open = sum(v for k, v in op.items() if k in NON_OP)
        non_op_close = sum(v for k, v in cl.items() if k in NON_OP)
        kinds = sorted(set(k for k in list(op) + list(cl) if k in NON_OP and
                           (op.get(k, 0) + cl.get(k, 0)) >= EPS))
        low = [L for L in st["layers"] if L.conf == "낮음"]
        if non_op_open < EPS and non_op_close < EPS:
            mixed.append({"account": acc, "해당없음": True,
                          "근거": "분개장 추적 — 전기말·당기말 모두 영업 성격만 남는다",
                          "확인": ["%s %s (%s)" % (L.party or "거래처 모름", "{:,.0f}".format(L.initial),
                                                  L.basis) for L in low][:5]})
        else:
            kind = kinds[0] if len(kinds) == 1 else "/".join(kinds)
            mixed.append({"account": acc, "성격": {"이자": "이자성"}.get(kind, kind),
                          "전기말_비영업": non_op_open, "당기말_비영업": non_op_close,
                          "근거": "분개장 추적 — 전기말 명세서의 거래처 층과 당기 전표의 원천 계정",
                          "확인": ["%s %s (%s)" % (L.party or "거래처 모름", "{:,.0f}".format(L.initial),
                                                  L.basis) for L in low][:5]})
        detail.append({"account": acc, "전기말": op, "당기말": dict(cl)})
    out["활동혼합계정"] = mixed
    out["성격별잔액"] = detail

    dep = defaultdict(float)
    cap = defaultdict(float)
    lease = {"원금 상환": 0.0, "이자 지급": 0.0, "신규 인식": 0.0, "유동성 대체": 0.0}
    borrow = defaultdict(lambda: {"차입": 0.0, "상환": 0.0, "환산": 0.0, "유동성 대체": 0.0})
    noncash = []
    for v, C, pieces, pairs in done:
        lease_voucher = any(ctx.role(l["account"]) == "lease" for l in v["lines"])
        for p in pieces:
            acc = p["line"]["account"]
            r = ctx.role(acc)
            if r == "lease":
                lease["원금 상환" if p["amount"] < 0 else "신규 인식"] += -p["amount"] if p["amount"] < 0 else 0
            if r == "int_out" and (lease_voucher or "리스" in acc):
                lease["이자 지급"] += -p["amount"]
            if r == "borrow":
                borrow[acc]["차입" if p["amount"] > 0 else "상환"] += abs(p["amount"])
        for a, b, amt in pairs:
            ra, rb = ctx.role(a["account"]), ctx.role(b["account"])
            # 감가상각 — 누계액 대변의 짝
            for x, y in ((a, b), (b, a)):
                if ctx.role(x["account"]) == "contra" and "누계액" in x["account"] and x["s"] < 0:
                    ky = ctx.kind(y["account"])
                    if ky == "expense":
                        dep[y["account"]] += amt
                    else:
                        cap[y["account"]] += amt
            # 무형자산을 직접 줄인 상각
            for x, y in ((a, b), (b, a)):
                if ctx.role(x["account"]) == "invest" and x["s"] < 0 and "상각" in y["account"] \
                        and ctx.kind(y["account"]) == "expense":
                    dep[y["account"]] += amt
            if {ra, rb} == {"lease", "invest"} and any("사용권" in z["account"] for z in (a, b)):
                lease["신규 인식"] += amt
            if ra == rb == "lease":
                lease["유동성 대체"] += amt
            for x, y in ((a, b), (b, a)):
                if ctx.role(x["account"]) == "borrow" and ctx.role(y["account"]) == "fx":
                    borrow[x["account"]]["환산"] += amt if x["s"] < 0 else -amt
            if ra == rb == "borrow":
                borrow[b["account"] if b["s"] < 0 else a["account"]]["유동성 대체"] += amt
            # 비현금거래 후보 — 재무상태표 계정끼리의 짝만
            ka, kb = ctx.kind(a["account"]), ctx.kind(b["account"])
            if ka in ("revenue", "expense") or kb in ("revenue", "expense"):
                continue
            if "cash" in (ra, rb):
                continue
            dr_l, cr_l = (a, b) if a["s"] > 0 else (b, a)
            rd, rc = ctx.role(dr_l["account"]), ctx.role(cr_l["account"])
            if "contra" in (rd, rc) and ("invest" in (rd, rc) or "disposal" in (rd, rc)):
                verdict, why = "제외", "처분·폐기 장부액 제거 — 처분 거래의 일부다"
            elif "equity_other" in (rd, rc) or "retained" in (rd, rc):
                verdict, why = "제외", "기타포괄손익·자본 직접 반영 — 투자·재무 거래가 아니다"
            elif rd == "tracked" and rc == "tracked":
                verdict, why = "제외", "경유 계정끼리의 상계"
            elif (rd == "invest" and rc == "tracked") or (rd == "tracked" and rc == "invest"):
                verdict, why = "주석", "자산 취득·처분 미지급(미수)"
            elif rd == "invest" and rc == "invest":
                verdict, why = "주석", "자산 계정 간 대체 (건설중인자산 본계정 대체 등)"
            elif rd in ("borrow", "lease") and rc in ("borrow", "lease"):
                verdict, why = "주석", "유동성 대체"
            elif {rd, rc} == {"invest", "lease"}:
                verdict, why = "주석", "사용권자산·리스부채 신규 인식"
            elif "invest" in (rd, rc) or "borrow" in (rd, rc) or "lease" in (rd, rc) \
                    or "finance" in (rd, rc):
                verdict, why = "주석", "투자·재무 계정이 낀 비현금 거래"
            else:
                continue
            noncash.append({"voucher": v["id"], "date": v["date"], "차변": dr_l["account"],
                            "대변": cr_l["account"], "amount": amt, "memo": v["lines"][0]["memo"],
                            "판정": verdict, "이유": why})
    out["감가상각비"] = {"비용 계상": dict(dep), "제조원가·자산 산입": dict(cap),
                        "합계": sum(dep.values()) + sum(cap.values())}
    out["리스"] = lease
    out["차입금"] = {k: dict(v) for k, v in borrow.items()}
    out["비현금거래"] = noncash
    dl = defaultdict(float)
    for r in rows:
        if r["line"] in (L_INT_IN, L_INT_OUT, L_DIV_IN, L_DIV_OUT, L_TAX):
            dl[r["line"]] += r["amount"]
    out["이자·배당·법인세"] = dict(dl)
    return out


# ────────────────────────────────────────────── 환산 (해외 종속기업)
def translate(res, rates):
    """직접법 줄은 평균환율로, 환율변동효과는 기초현금·순현금흐름에서 따로 낸다 (제1021호 40,
    제1007호 25·28). 조각마다 × 평균환율 을 반올림하지 않고 합해서 합계가 어긋나지 않게 한다."""
    ro, ra, rc = float(rates["open"]), float(rates["avg"]), float(rates["close"])
    lines = [dict(x, amount=x["amount"] * ra) for x in res["direct"]]
    totals = OrderedDict((a, sum(x["amount"] for x in lines if x["activity"] == a))
                         for a in ("영업", "투자", "재무"))
    own_fx = sum(x["amount"] for x in lines if x["activity"] == "환율")
    out = {"rates": {"open": ro, "avg": ra, "close": rc}, "direct": lines}
    op, ch = res["cash"]["opening"], res["cash"]["change"]
    if op is None:
        out["totals"] = dict(totals)
        out["note"] = "전기이월 현금이 없어 환율변동효과를 못 냈다"
        return out
    # 기능통화 안의 환율 조각(외화예금 환산)은 ch 에 이미 들어 있다. 평균환율로 옮긴 몫을 더한다
    totals["환율"] = op * (rc - ro) + ch * (rc - ra) + own_fx
    totals["합계"] = sum(totals[a] for a in ("영업", "투자", "재무", "환율"))
    beg, end = op * ro, (op + ch) * rc
    out["totals"] = {k: round(v, 2) for k, v in totals.items()}
    out["cash"] = {"opening": round(beg, 2), "closing": round(end, 2), "change": round(end - beg, 2)}
    out["check"] = round(end - beg - totals["합계"], 2)
    return out


# ────────────────────────────────────────────── 정산표(간접법)와 맞추기
def dir_key(label):
    t = norm_account(label)
    for k, words in (("int_in", ("이자", "수")), ("int_out", ("이자", "지급")),
                     ("div_in", ("배당", "수")), ("div_out", ("배당", "지급")),
                     ("tax", ("법인세",))):
        if all(w in t for w in words) and not (k == "int_in" and "지급" in t) \
                and not (k == "div_in" and "지급" in t):
            return k
    return None


def harmonize(res, allocations):
    """직접법 줄 이름을 정산표 배분의 표시항목 이름에 맞춘다.

    같은 계정·같은 그룹에 배분이 있으면 그 태그를 쓴다. 이름이 맞아야 줄마다 대사할 수 있다.
    """
    by_acc = defaultdict(lambda: defaultdict(float))
    dir_tags = {}
    for x in allocations or []:
        g = x.get("group")
        if g in ("INV_IN", "INV_OUT", "FIN_IN", "FIN_OUT"):
            by_acc[(norm_account(x.get("account")), g)][x.get("tag")] += abs(float(x.get("amount") or 0))
        if g == "DIR":
            k = dir_key(x.get("tag"))
            if k:
                dir_tags[k] = x.get("tag")
    for r in res["pieces"]:
        g = r.get("group")
        if g in ("INV_IN", "INV_OUT", "FIN_IN", "FIN_OUT"):
            for acc in (r.get("origin_acc"), r.get("account")):
                if not acc:
                    continue
                cand = by_acc.get((norm_account(acc), g))
                if cand:
                    r["line"] = max(cand.items(), key=lambda kv: kv[1])[0]
                    break
        elif g == "DIR" or r.get("line") in (L_INT_IN, L_INT_OUT, L_DIV_IN, L_DIV_OUT, L_TAX):
            k = dir_key(r["line"])
            if k and k in dir_tags:
                r["line"] = dir_tags[k]
    by = OrderedDict()
    for r in res["pieces"]:
        k = (r["activity"], r["group"], r["line"])
        by[k] = by.get(k, 0.0) + r["amount"]
    res["direct"] = [{"activity": a, "group": g, "line": lab, "amount": v} for (a, g, lab), v in by.items()]
    return res


def compare(res, allocations):
    """활동 합계와 투자·재무·직접법 줄을 정산표 배분과 맞춘다."""
    ind = defaultdict(float)
    tag = defaultdict(float)
    for x in allocations or []:
        g, a = x.get("group"), float(x.get("amount") or 0)
        act = ("영업" if g in ("NI", "DIR", "REV", "EXP", "WC") else
               "투자" if g in ("INV_IN", "INV_OUT") else
               "재무" if g in ("FIN_IN", "FIN_OUT") else
               "환율" if g == "FX" else None)
        if act:
            ind[act] += a
        if g in ("INV_IN", "INV_OUT", "FIN_IN", "FIN_OUT", "DIR"):
            tag[(g, x.get("tag"))] += a
    has_ni = any(x.get("group") == "NI" for x in allocations or [])
    t = res.get("translated") or {}
    direct_tot = t.get("totals") or res["totals"]
    acts = []
    for a in ("영업", "투자", "재무", "환율"):
        d = float(direct_tot.get(a) or 0)
        if a == "영업" and not has_ni:
            # cf_alloc 에는 당기순이익 줄이 없다. 영업 합계는 cf_work.json 이나 cf_run 에서 맞춘다
            acts.append({"activity": a, "direct": d, "indirect": None, "diff": None,
                         "note": "배분에 당기순이익(NI)이 없어 비교하지 않았다. cf_work.json 을 준다"})
            continue
        acts.append({"activity": a, "direct": d, "indirect": ind.get(a, 0.0), "diff": d - ind.get(a, 0.0)})
    dtag = defaultdict(float)
    for x in (t.get("direct") or res["direct"]):
        if x["group"] in ("INV_IN", "INV_OUT", "FIN_IN", "FIN_OUT", "DIR"):
            dtag[(x["group"], x["line"])] += x["amount"]
    lines = []
    for k in sorted(set(tag) | set(dtag), key=lambda k: (k[0], str(k[1]))):
        lines.append({"group": k[0], "line": k[1], "direct": dtag.get(k, 0.0),
                      "indirect": tag.get(k, 0.0), "diff": dtag.get(k, 0.0) - tag.get(k, 0.0)})
    return {"activities": acts, "lines": lines}


# ────────────────────────────────────────────── 엑셀
def _styles():
    from openpyxl.styles import Alignment, Font, PatternFill
    return {"head": (Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")),
            "sec": (Font(bold=True), PatternFill("solid", fgColor="E9EFF7")),
            "warn": PatternFill("solid", fgColor="FDF3E1"),
            "num": '#,##0;(#,##0);"-"', "wrap": Alignment(wrap_text=True, vertical="top")}


def write_sheets(wb, res, disclosure_sheet=None, prefix=""):
    """현금귀속표·직접법CF 두 시트를 붙인다. 직접법 숫자는 귀속표를 SUMIFS 한다.

    해외 종속기업(환산)이면 귀속표에 표시통화 금액 열(기능통화 × 평균환율)을 더하고
    직접법CF 는 그 열을 합한다. 환율변동효과와 기초·기말 현금은 표시통화로 맞춘다.
    """
    from openpyxl.utils import get_column_letter as CL
    S = _styles()
    tr = res.get("translated")
    tn, dn = prefix + "현금귀속표", prefix + "직접법CF"
    for n in (tn, dn):
        if n in wb.sheetnames:
            del wb[n]
    ws = wb.create_sheet(tn)
    heads = ["번호", "전표번호", "일자", "분개장 행", "계정과목", "거래처", "적요", "현금",
             "활동", "표시항목", "그룹", "근거", "원천", "신뢰"]
    widths = [6, 12, 11, 8, 26, 18, 34, 16, 7, 24, 8, 34, 30, 6]
    if tr:
        heads.append("표시통화 금액")
        widths.append(18)
    ws.append(["현금 귀속표 — 분개장의 현금을 전표 줄 단위로 활동·표시항목에 붙인 것. 직접법CF 가 이 표를 합한다"
               + (" (현금 열은 기능통화, 마지막 열은 × 평균환율 %s)" % tr["rates"]["avg"] if tr else "")])
    ws.append([])
    for i, (h, w) in enumerate(zip(heads, widths), start=1):
        c = ws.cell(3, i, h)
        c.font, c.fill = S["head"]
        ws.column_dimensions[CL(i)].width = w
    ra = tr["rates"]["avg"] if tr else None
    for i, r in enumerate(res["pieces"], start=1):
        row = [i, r["voucher"], r["date"], r.get("row"), r["account"], r.get("party"), r.get("memo"),
               round(r["amount"]), r["activity"], r["line"], r["group"], r.get("basis"),
               r.get("origin"), r.get("conf")]
        if tr:
            row.append(r["amount"] * ra)
        ws.append(row)
        if r.get("conf") == "낮음":
            for c in ws[ws.max_row]:
                c.fill = S["warn"]
    last = ws.max_row
    for col in ((8, 15) if tr else (8,)):
        for row in ws.iter_rows(min_row=4, min_col=col, max_col=col):
            for c in row:
                c.number_format = S["num"]
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = "A3:%s%d" % (CL(len(heads)), last)

    d = wb.create_sheet(dn)
    amt_col = "O" if tr else "H"
    rng = lambda col: "'%s'!$%s$4:$%s$%d" % (tn, col, col, max(last, 4))
    d.append(["직접법 현금흐름표 (분개장에서)", None,
              "현금귀속표를 활동·표시항목으로 합친 값" + (" — 표시통화" if tr else "")])
    d["A1"].font = S["sec"][0]
    d.append([])
    d.append(["과목", "금액", "근거"])
    for i in (1, 2, 3):
        d.cell(3, i).font, d.cell(3, i).fill = S["head"]
    d.column_dimensions["A"].width = 38
    d.column_dimensions["B"].width = 18
    d.column_dimensions["C"].width = 52
    heads_row = {}
    for act in ("영업", "투자", "재무"):
        r0 = d.max_row + 1
        d.append(["%s활동 현금흐름" % act, None, None])
        heads_row[act] = r0
        d.cell(r0, 1).font, d.cell(r0, 1).fill = S["sec"]
        labs = [x["line"] for x in res["direct"] if x["activity"] == act]
        if act == "영업":
            labs = [l for l in OP_ORDER if l in labs] + [l for l in labs if l not in OP_ORDER]
        seen = []
        for lab in labs:
            if lab in seen:
                continue
            seen.append(lab)
            d.append(["  " + lab, '=SUMIFS(%s,%s,"%s",%s,"%s")' % (rng(amt_col), rng("I"), act, rng("J"), lab),
                      "현금귀속표에서 활동=%s, 표시항목=%s 인 줄" % (act, lab)])
        d.cell(r0, 2).value = ("=SUM(B%d:B%d)" % (r0 + 1, d.max_row)) if d.max_row > r0 else 0
    fx_row = d.max_row + 1
    if tr:
        d.append(["현금및현금성자산의 환율변동효과", tr.get("totals", {}).get("환율", 0),
                  "기초현금 × (기말 − 기초환율) + 순현금흐름 × (기말 − 평균환율)"])
    else:
        d.append(["현금및현금성자산의 환율변동효과", '=SUMIFS(%s,%s,"환율")' % (rng("H"), rng("I")),
                  "현금귀속표에서 활동=환율 (외화예금 환산)"])
    tot = d.max_row + 1
    d.append(["현금및현금성자산의 순증감", "=B%d+B%d+B%d+B%d" % (heads_row["영업"], heads_row["투자"],
                                                              heads_row["재무"], fx_row), None])
    d.cell(tot, 1).font = S["sec"][0]
    chk = d.max_row + 1
    if tr and tr.get("cash"):
        d.append(["분개장 현금 순증감 (표시통화)", tr["cash"]["change"],
                  "기말 현금 × 기말환율 %s − 기초 현금 × 기초환율 %s" % (tr["rates"]["close"], tr["rates"]["open"])])
    else:
        d.append(["분개장 현금 계정 순증감", round(res["cash"]["change"]), "현금 계정 줄의 차변 − 대변"])
    d.append(["차이 (0 이어야 한다)", "=B%d-B%d" % (tot, chk), None])
    if res["cash"].get("opening") is not None:
        cash = (tr or {}).get("cash") or res["cash"]
        d.append(["기초 현금및현금성자산", cash["opening"], "분개장 전기이월"])
        d.append(["기말 현금및현금성자산", cash["closing"], "전기이월 + 분개장 현금 순증감"])
    if tr:
        d.append([])
        d.append(["기능통화 합계 (참고)", None, "환산 전 금액. 기초 %s · 평균 %s · 기말 %s"
                  % (tr["rates"]["open"], tr["rates"]["avg"], tr["rates"]["close"])])
        for act in ("영업", "투자", "재무"):
            d.append(["  %s" % act, round(res["totals"][act]), "현금귀속표 현금 열"])
        d.append(["  분개장 현금 순증감", round(res["cash"]["change"]), None])
    for row in d.iter_rows(min_row=4, min_col=2, max_col=2):
        for c in row:
            c.number_format = S["num"]
    if disclosure_sheet and disclosure_sheet in wb.sheetnames:
        d.append([])
        d.append(["정산표(간접법)와 대사", None, "두 원천이 같은 현금에 도달해야 분류가 맞다"])
        d.cell(d.max_row, 1).font = S["sec"][0]
        ws_d = wb[disclosure_sheet]
        for act, label in (("영업", "영업활동현금흐름"), ("투자", "투자활동현금흐름"),
                           ("재무", "재무활동현금흐름"), ("환율", "현금및현금성자산에 대한 환율변동효과")):
            ref = None
            for r in range(1, ws_d.max_row + 1):
                if norm_account(ws_d.cell(r, 2).value) == norm_account(label):
                    ref = "'%s'!C%d" % (disclosure_sheet, r)
                    break
            if not ref:
                continue
            src = "B%d" % (fx_row if act == "환율" else heads_row[act])
            d.append(["  %s — 직접법 − 간접법" % act, "=%s-%s" % (src, ref),
                      "0 이 아니면 분류가 갈린 것이다. 현금귀속표를 이 활동으로 걸러 본다"])
            d.cell(d.max_row, 2).number_format = S["num"]
    return tn, dn


SHEETS = ("현금귀속표", "직접법CF", "경유계정추적", "선입력초안", "분개장_확인목록", "간접법대사")


def write_workbook(res, path, comparison=None):
    """단독 실행 산출물."""
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    write_all(wb, res, comparison)
    wb.save(path)
    _scrub_props(path)
    return path


def write_all(wb, res, comparison=None, disclosure_sheet=None):
    """현금귀속표·직접법CF·경유계정추적·선입력초안·분개장_확인목록 (+ 간접법대사).

    cf_run 은 공시용(CF) 가 든 산출물에 붙인다. 그때는 직접법CF 가 공시용(CF) 를 수식으로
    물고 대사하므로 간접법대사 시트는 만들지 않는다.
    """
    from openpyxl.utils import get_column_letter as CL
    S = _styles()
    for n in SHEETS:
        if n in wb.sheetnames:
            del wb[n]
    write_sheets(wb, res, disclosure_sheet)
    t = wb.create_sheet("경유계정추적")
    t.append(["경유 계정 추적 — 거래처별 잔액 층. 현금 결제가 먼저 생긴 층부터 지우며 성격을 이어받는다"])
    t.append([])
    heads = ["계정", "거래처", "남은 잔액", "성격", "원천", "원천 계정", "신뢰", "근거", "전기말 층"]
    for i, h in enumerate(heads, start=1):
        c = t.cell(3, i, h)
        c.font, c.fill = S["head"]
        t.column_dimensions[CL(i)].width = [18, 18, 16, 8, 34, 18, 6, 30, 8][i - 1]
    for acc, st in res["tracking"].items():
        for L in st["layers"]:
            t.append([acc, L["party"] or "(모름)", round(L["remaining"]), L["nature"], L["origin"],
                      L["origin_account"], L["confidence"], L["basis"], "예" if L["opening"] else ""])
            t.cell(t.max_row, 3).number_format = S["num"]
        t.append([acc + " — 전기말 구성", None, None, json.dumps(st["opening"], ensure_ascii=False)])
        t.append([acc + " — 기말 구성", None, None, json.dumps(st["closing"], ensure_ascii=False)])
        t.append([])
    p = wb.create_sheet("선입력초안")
    p.append(["선입력 초안 — 분개장에서 뽑았다. 확인한 뒤 cf_alloc 의 inputs 로 옮긴다. 초안이지 확정값이 아니다"])
    p.column_dimensions["A"].width = 30
    p.column_dimensions["B"].width = 18
    p.column_dimensions["C"].width = 18
    p.column_dimensions["D"].width = 60
    dr = res["draft"]
    p.append([])
    p.append(["[활동 혼합 계정]", "전기말 비영업", "당기말 비영업", "성격 · 근거 · 확인"])
    for m in dr["활동혼합계정"]:
        if m.get("해당없음"):
            p.append([m["account"], 0, 0, "해당없음 — %s" % m["근거"]])
        else:
            p.append([m["account"], round(m["전기말_비영업"]), round(m["당기말_비영업"]),
                      "%s — %s%s" % (m["성격"], m["근거"],
                                     (" / 확인: " + "; ".join(m["확인"])) if m.get("확인") else "")])
    p.append([])
    p.append(["[감가상각비 배분]", "금액"])
    for k, v in dr["감가상각비"]["비용 계상"].items():
        p.append(["  " + k, round(v), "비용으로 계상 (손익계산서에 보인다)"])
    for k, v in dr["감가상각비"]["제조원가·자산 산입"].items():
        p.append(["  " + k, round(v), "누계액 대변의 짝이 비용이 아니다 — 제조원가·자산 산입분"])
    p.append(["  합계", round(dr["감가상각비"]["합계"]), "유형자산명세서 총액과 맞춰 본다"])
    p.append([])
    p.append(["[리스]", "금액"])
    for k, v in dr["리스"].items():
        p.append(["  " + k, round(v)])
    p.append([])
    p.append(["[차입금]", "차입", "상환", "환산 · 유동성 대체"])
    for k, v in dr["차입금"].items():
        p.append(["  " + k, round(v["차입"]), round(v["상환"]),
                  "환산 %s · 유동성 대체 %s" % ("{:,.0f}".format(v["환산"]), "{:,.0f}".format(v["유동성 대체"]))])
    p.append([])
    p.append(["[이자·배당·법인세 현금]", "금액"])
    for k, v in dr["이자·배당·법인세"].items():
        p.append(["  " + k, round(v)])
    p.append([])
    p.append(["[비현금거래 후보]", "금액", "판정", "차변 / 대변 · 이유 · 전표"])
    for n in dr["비현금거래"]:
        p.append(["  %s → %s" % (n["차변"], n["대변"]), round(n["amount"]), n["판정"],
                  "%s · 전표 %s %s" % (n["이유"], n["voucher"], n["memo"])])
    for row in p.iter_rows(min_row=3, min_col=2, max_col=3):
        for c in row:
            if isinstance(c.value, (int, float)):
                c.number_format = S["num"]
    f = wb.create_sheet("분개장_확인목록")
    f.append(["확인 목록 — 기본값·낮은 신뢰로 정한 것과 짝이 안 맞은 전표. 사람이 본다"])
    f.append([])
    for i, h in enumerate(["구분", "전표번호", "일자", "계정", "금액", "내용"], start=1):
        c = f.cell(3, i, h)
        c.font, c.fill = S["head"]
        f.column_dimensions[CL(i)].width = [12, 12, 11, 18, 16, 80][i - 1]
    for x in res["flags"]:
        f.append([x.get("kind"), x.get("voucher"), x.get("date"), x.get("account"),
                  round(x.get("amount") or 0), x.get("note")])
        f.cell(f.max_row, 5).number_format = S["num"]
    if comparison:
        c = wb.create_sheet("간접법대사")
        c.append(["정산표(간접법)와 대사 — 활동 합계와 투자·재무·직접법 줄"])
        c.append([])
        c.append(["활동", "분개장(직접법)", "정산표(간접법)", "차이"])
        for x in comparison["activities"]:
            if x["indirect"] is None:
                c.append([x["activity"], round(x["direct"]), None, None, x.get("note")])
                continue
            c.append([x["activity"], round(x["direct"]), round(x["indirect"]), round(x["diff"])])
        c.append([])
        c.append(["그룹", "표시항목", "분개장", "정산표", "차이"])
        for x in comparison["lines"]:
            c.append([x["group"], x["line"], round(x["direct"]), round(x["indirect"]), round(x["diff"])])
    return wb


def result_json(res):
    """JSON 으로 내보낼 모양 (Layer 객체 없이)."""
    out = dict(res)
    out["pieces"] = [{k: v for k, v in r.items() if k not in ("pending", "layers")} for r in res["pieces"]]
    return out


# ────────────────────────────────────────────── 실행
def run(spec, base_dir="", accounts=None, inputs=None, basis=None, allocations=None):
    """cf_run 이 부른다. spec = cf_map 의 journal 블록."""
    path = spec["file"] if os.path.isabs(spec["file"]) else os.path.join(base_dir, spec["file"])
    vouchers, chart, opening, meta = read_journal(path, spec.get("sheet"), spec)
    sched = spec.get("schedule")
    if sched and not os.path.isabs(sched):
        sched = os.path.join(base_dir, sched)
    schedule = read_schedule(sched) if sched else []
    sides = {}
    for a in accounts or []:
        sides[norm_account(a["account"])] = a.get("side")
    # 분개장에 전기이월 시트가 없을 때만 정산표 전기말을 쓴다. 섞으면 현금이 두 번 잡힌다
    # (정산표는 '현금및현금성자산', 분개장은 '보통예금'처럼 이름이 다르다)
    if not opening:
        for a in accounts or []:
            opening[norm_account(a["account"])] = float(a.get("pri") or 0)
    pol = (inputs or {}).get("회계정책") or {}
    ctx = Context(chart=chart, sides=sides, cash_accounts=spec.get("cash_accounts"),
                  basis=basis or pol.get("기준") or "ifrs", policy_text=pol)
    res = analyze(vouchers, ctx, schedule, opening, meta, spec.get("rates"))
    if allocations:
        harmonize(res, allocations)
        if res.get("translated"):
            res["translated"] = translate(res, spec["rates"])
    return res


def summary_for_work(res, allocations=None, gate="fail"):
    """cf_work.json 에 넣을 요약. 조각 전체는 따로 저장한다."""
    out = {"meta": res["meta"], "totals": (res.get("translated") or {}).get("totals") or res["totals"],
           "cash": res["cash"], "direct": (res.get("translated") or {}).get("direct") or res["direct"],
           "draft": res["draft"], "gate": gate,
           "low_confidence": [dict(voucher=r["voucher"], account=r["account"], amount=r["amount"],
                                   activity=r["activity"], line=r["line"], basis=r.get("basis"))
                              for r in res["pieces"] if r.get("conf") == "낮음"],
           "flags": res["flags"][:200]}
    if res.get("translated"):
        out["translated"] = {k: v for k, v in res["translated"].items() if k != "direct"}
    if allocations is not None:
        out["compare"] = compare(res, allocations)
    return out


def main():
    _utf8()
    ap = argparse.ArgumentParser(description="분개장에서 현금을 전표 단위로 따라간다 — 직접법과 선입력 초안")
    ap.add_argument("--journal", help="분개장 xlsx")
    ap.add_argument("--sheet", help="분개장 시트 이름")
    ap.add_argument("--schedule", help="경유 계정의 전기말 명세서 xlsx")
    ap.add_argument("--map", help="cf_map.json (journal 블록을 쓴다)")
    ap.add_argument("--basis", help="ifrs / kgaap / ifrs1118")
    ap.add_argument("--rates", help="해외 종속기업 환율 기초,평균,기말 (예: 9.92,10,10)")
    ap.add_argument("--alloc", action="append", default=[],
                    help="cf_work.json 또는 cf_alloc.json. 주면 정산표와 대사한다 (영업 합계는 cf_work.json 이라야 맞춘다)")
    ap.add_argument("--out", help="엑셀 산출 경로")
    ap.add_argument("--json", help="JSON 산출 경로")
    a = ap.parse_args()

    spec = {}
    base = os.getcwd()
    if a.map:
        with io.open(a.map, encoding="utf-8") as f:
            cmap = json.load(f)
        spec = dict(cmap.get("journal") or {})
        base = os.path.dirname(os.path.abspath(a.map))
        if not spec:
            sys.stdout.write("cf_map.json 에 journal 블록이 없다. --journal 로 파일을 준다\n")
            return 2
        a.basis = a.basis or (cmap.get("meta") or {}).get("gaap")
    if a.journal:
        spec["file"] = os.path.abspath(a.journal)
    if a.sheet:
        spec["sheet"] = a.sheet
    if a.schedule:
        spec["schedule"] = os.path.abspath(a.schedule)
    if a.rates:
        o, m, c = [float(x) for x in a.rates.split(",")]
        spec["rates"] = {"open": o, "avg": m, "close": c}
    if not spec.get("file"):
        ap.error("--journal 이나 --map 을 준다")
    allocs, inputs = [], None
    for p in a.alloc:
        with io.open(p, encoding="utf-8") as f:
            d = json.load(f)
        allocs += d.get("allocations") or []
        inputs = d.get("inputs") or inputs
    res = run(spec, base, inputs=inputs, basis=a.basis, allocations=allocs or None)
    cmpd = compare(res, allocs) if allocs else None

    m = res["meta"]
    w = sys.stdout.write
    w("분개장 %s  전표 %d개 (현금 전표 %d개) · %d줄 · 기준 %s\n"
      % (os.path.basename(m.get("file", "")), m["vouchers"], m["cash_vouchers"], m["lines"], m["basis"]))
    tot = res["totals"]
    w("직접법  영업 %s · 투자 %s · 재무 %s · 합계 %s  (분개장 현금 순증감 %s)\n"
      % tuple("{:,.0f}".format(x) for x in (tot["영업"], tot["투자"], tot["재무"], tot["합계"],
                                             res["cash"]["change"])))
    if res.get("translated"):
        tt = res["translated"]["totals"]
        w("환산    영업 %s · 투자 %s · 재무 %s · 환율 %s · 합계 %s\n"
          % tuple("{:,.0f}".format(tt.get(k, 0)) for k in ("영업", "투자", "재무", "환율", "합계")))
    for x in res["direct"]:
        w("   %-4s %-8s %-28s %18s\n" % (x["activity"], x["group"], x["line"][:28], "{:,.0f}".format(x["amount"])))
    dr = res["draft"]
    w("\n선입력 초안 — 활동 혼합 계정\n")
    for mm in dr["활동혼합계정"]:
        if mm.get("해당없음"):
            w("   %-10s 해당없음\n" % mm["account"])
        else:
            w("   %-10s %-6s 전기말 %s · 당기말 %s\n" % (mm["account"], mm["성격"],
                                                      "{:,.0f}".format(mm["전기말_비영업"]),
                                                      "{:,.0f}".format(mm["당기말_비영업"])))
    dep = dr["감가상각비"]
    w("감가상각비 — 비용 계상 %s · 제조원가·자산 산입 %s · 합계 %s\n"
      % ("{:,.0f}".format(sum(dep["비용 계상"].values())),
         "{:,.0f}".format(sum(dep["제조원가·자산 산입"].values())), "{:,.0f}".format(dep["합계"])))
    w("리스 — %s\n" % ", ".join("%s %s" % (k, "{:,.0f}".format(v)) for k, v in dr["리스"].items()))
    w("비현금거래 후보 %d건 (주석 %d건)\n" % (len(dr["비현금거래"]),
                                          sum(1 for n in dr["비현금거래"] if n["판정"] == "주석")))
    low = [r for r in res["pieces"] if r.get("conf") == "낮음"]
    w("확인 목록 %d건 (낮은 신뢰 조각 %d개)\n" % (len(res["flags"]), len(low)))
    if cmpd:
        w("\n정산표와 대사\n")
        for x in cmpd["activities"]:
            if x["indirect"] is None:
                w("   %-4s 분개장 %18s  — %s\n" % (x["activity"], "{:,.0f}".format(x["direct"]), x["note"]))
                continue
            w("   %-4s 분개장 %18s  정산표 %18s  차이 %14s\n"
              % (x["activity"], "{:,.0f}".format(x["direct"]), "{:,.0f}".format(x["indirect"]),
                 "{:,.0f}".format(x["diff"])))
        bad = [x for x in cmpd["lines"] if abs(x["diff"]) >= EPS]
        w("   줄 대사 %d개 중 차이 %d개\n" % (len(cmpd["lines"]), len(bad)))
        for x in bad[:12]:
            w("     %-8s %-26s 분개장 %16s  정산표 %16s\n" % (x["group"], x["line"], "{:,.0f}".format(x["direct"]),
                                                          "{:,.0f}".format(x["indirect"])))
    if a.out:
        write_workbook(res, a.out, cmpd)
        w("\n엑셀: %s\n" % a.out)
    if a.json:
        with io.open(a.json, "w", encoding="utf-8") as f:
            json.dump(result_json(res), f, ensure_ascii=False, indent=1, default=str)
        w("JSON: %s\n" % a.json)
    return 0


if __name__ == "__main__":
    sys.exit(main())
