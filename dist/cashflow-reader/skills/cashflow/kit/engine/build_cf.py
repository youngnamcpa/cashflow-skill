# -*- coding: utf-8 -*-
"""정산표에 현금흐름표 시트 3개를 만든다.

    공시용(CF)     재무제표 단의 현금흐름표
    CF검증         계정별 횡전개 태깅 워킹 (CF Working)
    CF주석 검토     주석 3종

usage:
    python build_cf.py --map cf_map.json [--out <출력.xlsx>]

원본 정산표는 건드리지 않는다. 사본을 만들어 거기에 시트를 추가한다.
합병승계(X) 열은 cf_map 의 meta.has_merger 가 true 일 때만 만든다.
"""
import os
import re
import sys
import shutil
import argparse
from collections import OrderedDict, defaultdict
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as CL

from cf_common import (parse_num, load_json, load_account_map, COLOR, NUMFMT, FONT_NAME,
                       FONT_SIZE, style_cell, norm_account, to_num, scrub, WC_LINE)

C_ACC, C_CUR, C_PRI, C_DIF, C_CHK = 2, 3, 4, 5, 6
ROW_GROUP, ROW_HEAD, ROW_FIRST = 5, 6, 7
SIDE_COL = 33                       # AG. 보조 검증 블록

# (그룹, 열 폭). 폭 2 는 태그 + 금액, 폭 1 은 금액만.
BASE_GROUPS = [("NI", 1), ("DIR", 2), ("REV", 2), ("EXP", 2), ("WC", 2),
               ("INV_OUT", 2), ("INV_IN", 2), ("FIN_OUT", 2), ("FIN_IN", 2),
               # 현금및현금성자산의 환율변동효과 (제1007호 28). 세 활동과 구분해
               # 별도 표시하는 항목이라 자리가 있어야 한다. 열이 없으면 배분이
               # 조용히 버려지고 그 계정의 검증만 어긋난다.
               ("FX", 2),
               ("MERGE", 1), ("ADJ", 1), ("NC_DR", 2), ("NC_CR", 2)]

_CELLREF = re.compile(r"(?<![A-Z0-9$])\$?[A-Z]{1,3}\$?(\d+)")
_SAFE_SHEET = re.compile(r"^[A-Za-z_가-힣][A-Za-z0-9_가-힣]*$")


def SR(name):
    """수식용 시트 참조. 인용부호가 필요한 이름만 감싼다 (엑셀이 저장하는 형태)."""
    return name if _SAFE_SHEET.match(name) else "'%s'" % name


def build_columns(has_merger, start=7):
    cols, c = OrderedDict(), start
    for g, w in BASE_GROUPS:
        if g == "MERGE" and not has_merger:
            continue
        if w == 1:
            cols[g] = (None, c)
            c += 1
        else:
            cols[g] = (c, c + 1)
            c += 2
    return cols, c - 1


def A(col, row):
    return "%s%d" % (CL(col), row)


def _is_detail(value, row):
    """명세행 판별. 소계행은 다른 행을 참조하고, 명세행은 자기 행만 참조한다."""
    if value is None:
        return False
    if not isinstance(value, str):
        return isinstance(value, (int, float))
    if not value.startswith("="):
        return False
    rows = {int(m) for m in _CELLREF.findall(value)}
    return True if not rows else rows == {row}


def st(ws, r, c, v=None, *, bold=False, num=False, fill=None, fg=None,
       align=None, wrap=False, border=True, indent=0):
    cell = ws.cell(row=r, column=c, value=v)
    style_cell(cell, bold=bold, numfmt=(NUMFMT if num else None), fill=fill,
               fg=fg, border=border, wrap=wrap,
               align=(align or ("right" if num else None)))
    if indent:
        from openpyxl.styles import Alignment
        cell.alignment = Alignment(indent=indent, vertical="center", wrap_text=wrap)
    return cell


def header(ws, r, c, v):
    return st(ws, r, c, v, bold=True, fill=COLOR["header_bg"],
              fg=COLOR["header_fg"], align="center", wrap=True)


def _direct_key(name):
    """직접법 줄을 다섯 갈래 중 하나로 접는다.

    회사마다 '이자수취 / 이자의 수취 / 이자수익의 수취', '법인세환급(납부) /
    법인세의 납부' 처럼 다르게 쓴다. 닫힌 목록이니 이름을 맞추려 들지 말고
    갈래로 접는다. cf_form.py 의 direct_key 와 같은 규칙이다.
    """
    n = norm_account(name)
    if "법인세" in n and ("납부" in n or "환급" in n):
        return "법인세"
    if "배당" in n:
        if "지급" in n:
            return "배당금지급"
        if "수취" in n or "수입" in n:
            return "배당금수취"
        return None
    if "이자" in n:
        if "지급" in n:
            return "이자지급"
        if "수취" in n or "수입" in n:
            return "이자수취"
    return None

class Builder:
    def __init__(self, wb, wbv, cmap, amap):
        self.wb, self.wbv, self.cmap, self.amap = wb, wbv, cmap, amap
        self.meta = cmap["meta"]
        # 기준 코드는 표기가 갈린다 — cf_map 은 "ifrs", inputs 는 "kifrs" 를
        # 써 왔다. 여기서 정규화하지 않으면 "kifrs" 가 KeyError 로 죽는다.
        g = str(self.meta.get("gaap", "ifrs")).lower().replace("-", "")
        self.gaap = "ifrs" if g in ("ifrs", "kifrs") else \
                    "kgaap" if g in ("kgaap", "gaap") else \
                    "ifrs1118" if g in ("ifrs1118", "kifrs1118") else g
        self.has_merger = bool(self.meta.get("has_merger"))
        if self.gaap not in amap["policy"]:
            raise SystemExit(
                "cf_map 의 meta.gaap 이 '%s' 다. ifrs(=kifrs), kifrs1118 또는 kgaap 로 적는다"
                % self.meta.get("gaap"))
        self.policy = amap["policy"][self.gaap]
        self.direct_on = bool(self.policy["direct_lines"])
        self.COL, self.LAST_COL = build_columns(self.has_merger)
        sn = cmap.get("sheet_names") or {}
        self.SN = {"disclosure": sn.get("disclosure", "공시용(CF)"),
                   "check": sn.get("check", "CF검증"),
                   "notes": sn.get("notes", "CF주석 검토")}
        self.preserve = bool(cmap.get("preserve_existing"))
        self.preserved = []
        self.rules = sorted(amap["rules"], key=lambda x: len(x["pattern"]),
                            reverse=True)
        self.accounts = []
        self.tags = {g: [] for g in self.COL}
        self.flags = []
        self.fx_cells = []
        self.lease_rows = []
        self.db_rows = []
        self.keyin_log = []     # (구분, 항목, 셀, 근거) 입력 대장 원천
        self.engine = None      # run_engine 이 채운다. 배분의 진실의 원천
        self.eng_by = {}
        self.gate_ok = True     # 3활동 합계 = 현금 증감 인지
        self.bad_cells = []     # 정산표 잔액 칸에 숫자가 아닌 값이 든 자리
        # 배분 파일이 준 직접법 산출 내역. 있으면 엑셀 직접법 블록이 이걸 그대로
        # 쓴다. 검증기와 엑셀이 다른 숫자를 쓰면 진실의 원천이 둘로 갈린다.
        self.direct_checks = {}

    def note_keyin(self, kind, item, cell, basis):
        self.keyin_log.append({"kind": kind, "item": item, "cell": cell,
                               "basis": basis})

    # ------------------------------------------------------------ 규칙
    def rule_of(self, account):
        a = norm_account(account)
        if not a:
            return None
        for r in self.rules:
            if norm_account(r["pattern"]) in a:
                return r
        return None

    # 사전에 없는 계정도 배분을 포기하지 않는다. 현금흐름표 작성원칙으로 추정한다.
    #   자산 증가 = 현금 유출, 부채·자본 증가 = 현금 유입 이 출발점이고,
    #   계정의 성격(차감계정 / 운전자본 / 투자자산 / 차입 / 자본)을 이름으로 가른다.
    _FB_ASSET = [
        (("감가상각누계액", "상각누계액"), "EXP", "감가상각비"),
        (("손상차손누계액",), "EXP", "손상차손"),
        (("대손충당금",), "EXP", "대손상각비(환입)"),
        (("평가충당금", "평가손실충당금"), "EXP", "재고자산평가손실(환입)"),
        (("현재가치할인차금", "현할차"), "REV", "이자수익"),
        (("대여금",), "INV_OUT", "장기대여금의 대여"),
        (("보증금", "예치금"), "INV_OUT", "기타비유동금융자산의 취득"),
        (("투자", "지분", "출자", "주식", "증권", "금융자산", "금융상품"),
         "INV_OUT", "기타비유동금융자산의 취득"),
        (("유형자산", "토지", "건물", "구축물", "기계", "차량", "비품", "공구",
          "시설", "건설중", "금형", "전산", "집기", "장치", "설비", "기구"),
         "INV_OUT", "유형자산의 취득"),
        (("무형자산", "권", "소프트웨어", "개발비"), "INV_OUT", "무형자산의 취득"),
        (("재고", "상품", "제품", "재공품", "원재료", "저장품", "미착", "부재료",
          "반제품", "미성"), "WC", "재고자산의 감소(증가)"),
        (("매출채권", "받을어음", "외상매출"), "WC", "매출채권의 감소(증가)"),
        (("미수", "선급", "선납", "가지급"), "WC", "기타유동자산의 감소(증가)"),
    ]
    _FB_LIAB = [
        (("리스부채",), "FIN_OUT", "리스료의 지급"),
        (("차입금", "사채", "차입"), "FIN_IN", "단기차입금의 증가"),
        (("이연법인세",), "EXP", "법인세비용"),
        (("퇴직", "확정급여"), "WC", "퇴직급여채무의 증가(감소)"),
        (("종업원급여",), "WC", "장기종업원급여채무의 증가(감소)"),
        (("충당부채", "충당금"), "EXP", "판매보증비"),
        (("매입채무", "지급어음"), "WC", "매입채무의 증가(감소)"),
        (("미지급금", "미지급비용", "미지급"), "WC", "기타금융부채의 증가(감소)"),
        (("예수", "선수", "계약부채", "부가"), "WC", "기타유동부채의 증가(감소)"),
        (("보증금",), "FIN_IN", "임대보증금의 증가"),
    ]
    _FB_EQUITY = [
        (("자본금", "주식발행초과금", "자본잉여금"), "FIN_IN", "유상증자"),
        (("자기주식",), "FIN_OUT", "자기주식의 취득"),
        (("이익잉여금", "결손금", "미처분"), "NI", None),
    ]

    def fallback_rule(self, account, side):
        a = norm_account(account)
        table = {"asset": self._FB_ASSET, "liability": self._FB_LIAB,
                 "equity": self._FB_EQUITY}.get(side) or []
        for keys, g, tag in table:
            if any(k in a for k in keys):
                gross = g in ("INV_OUT", "INV_IN", "FIN_OUT", "FIN_IN")
                alt = {"INV_OUT": ("INV_IN", tag and tag.replace("취득", "처분")
                                   .replace("대여", "회수")),
                       "FIN_IN": ("FIN_OUT", "단기차입금의 상환"),
                       "FIN_OUT": ("FIN_IN", "단기차입금의 증가")}.get(g)
                also = [{"g": alt[0], "t": alt[1]}] if (alt and alt[1]) else []
                return {"pattern": a, "type": "bs", "side": side,
                        "primary": {"g": g, "t": tag}, "also": also,
                        "gross": gross, "fallback": True,
                        "note": "사전에 없는 계정. 이름과 재무상태표 위치로 추정 분류"}
        # 마지막 기본값. 자산·부채는 영업 운전자본, 자본은 비현금.
        default = {"asset": ("WC", "기타유동자산의 감소(증가)"),
                   "liability": ("WC", "기타유동부채의 증가(감소)"),
                   "equity": ("NC_DR", "계정재분류")}.get(side, ("WC", "기타유동자산의 감소(증가)"))
        # fallback_default: 근거가 하나도 없는 기본값이다. 엔진은 이 계정의 잔여를 운전자본으로
        # 받지 않고 미설명으로 남긴다. 조용히 '기타유동자산의 감소(증가)'에 넣으면 예금·설비처럼
        # 영업이 아닌 계정이 영업활동에 섞인 채 검증을 통과한다.
        return {"pattern": a, "type": "bs", "side": side,
                "primary": {"g": default[0], "t": default[1]}, "also": [],
                "fallback": True, "fallback_default": True,
                "note": "사전에 없고 이름 신호도 없다. 잔여를 자동으로 넣지 않았다. "
                        "cf_alloc.json 에 이 계정의 배분을 적는다"}

    # 예금·수시입출 상품으로 보이는 이름. 현금 목록에도 제외 목록에도 없으면 묻는다.
    _DEPOSIT_KO = ("예금", "적금", "환매조건부", "양도성예금", "수시입출", "발행어음")
    _DEPOSIT_EN = re.compile(r"(?<![A-Z])(CMA|MMF|MMT|MMW|MMDA|RP|CD)(?![A-Z])")

    def looks_like_deposit(self, account):
        import unicodedata
        a = unicodedata.normalize("NFKC", norm_account(account)).upper()
        return any(k in a for k in self._DEPOSIT_KO) or bool(self._DEPOSIT_EN.search(a))

    def cash_excluded(self, account):
        """사전 cash_accounts.exclude 에 걸리는 이름이면 참. 회사가 cash_accounts 로 지정한 이름은 is_cash 가 먼저 본다."""
        a = norm_account(account)
        return any(norm_account(x) in a for x in self.amap["cash_accounts"]["exclude"])

    def excluded_deposit_rule(self, account):
        a = norm_account(account)
        kind = "장기금융상품" if "장기" in a else "단기금융상품"
        return {"pattern": a, "type": "bs", "side": "asset",
                "primary": {"g": "INV_OUT", "t": "%s의 취득" % kind},
                "also": [{"g": "INV_IN", "t": "%s의 처분" % kind}],
                "gross": True, "fallback": True,
                "note": "현금 제외 목록(사용제한예금 등)에 있어 현금이 아니다. 투자활동 금융상품으로 추정 분류. "
                        "유동·비유동 구분은 이름으로 정했으니 확인한다"}

    def is_cash(self, account):
        a = norm_account(account)
        ca = self.amap["cash_accounts"]
        # 회사가 cf_map.json 에 적은 현금 계정(선택 키 cash_accounts)은 사전보다 앞선다.
        # 이름이 정확히 같아야 한다 (기업자유예금, CMA 처럼 사전에 없는 예금)
        mine = self.cmap.get("cash_accounts") or []
        if any(norm_account(x) == a for x in mine):
            return True
        if any(norm_account(x) in a for x in ca["exclude"]):
            return False
        return any(norm_account(x) in a
                   for x in sorted(ca["include"], key=len, reverse=True))

    def is_overdraft(self, account):
        a = norm_account(account)
        return any(norm_account(x) in a
                   for x in self.amap["cash_accounts"]["overdraft"])

    # ------------------------------------------------------------ 엔진
    def read_pl_rows(self):
        """손익계산서 + 제조원가 명세행. 같은 계정명은 합친다."""
        merged = OrderedDict()
        for key in ("wtb_pl", "wtb_mc"):
            spec = self.cmap.get(key)
            if not spec or spec["sheet"] not in self.wbv.sheetnames:
                continue
            wsf, wsv = self.wb[spec["sheet"]], self.wbv[spec["sheet"]]
            last = spec.get("last_row") or wsf.max_row
            for r in range(spec["first_row"], last + 1):
                acc = ""
                for c in reversed(self._acct_cols(spec)):
                    acc = norm_account(wsf.cell(row=r, column=c).value)
                    if acc:
                        break
                if not acc:
                    continue
                if not _is_detail(wsf.cell(row=r, column=spec["col_cur"]).value, r):
                    continue
                v = to_num(wsv.cell(row=r, column=spec["col_cur"]).value)
                merged[acc] = merged.get(acc, 0.0) + v
        return [{"account": k, "cur": v} for k, v in merged.items()]

    def net_income_ref(self):
        """당기순이익이 있는 손익계산서 셀 참조. 숫자를 박지 않는다.

        엔진이 읽은 값과 같은 셀이므로 결과는 같지만, 조서를 받은 사람이 어디서 온
        숫자인지 눌러서 확인할 수 있고 정산표 손익이 수정되면 따라 움직인다.
        """
        spec = self.cmap.get("wtb_pl")
        if not spec or spec["sheet"] not in self.wb.sheetnames:
            return None
        want = norm_account(spec.get("net_income_account") or "당기순이익")
        wsf = self.wb[spec["sheet"]]
        last = spec.get("last_row") or wsf.max_row
        for r in range(spec["first_row"], last + 1):
            for c in self._acct_cols(spec):
                if want in norm_account(wsf.cell(row=r, column=c).value):
                    return "=%s!%s%d" % (SR(spec["sheet"]),
                                         CL(spec["col_cur"]), r)
        return None

    def pl_ref(self, account_pattern, *, exact_row=None):
        """손익계산서·제조원가에서 그 계정명 행들을 더하는 SUMIF 참조를 만든다.

        계정별 금액을 숫자로 박으면 정산표 손익이 바뀌어도 조서가 안 따라온다.
        접두 일치(태그&"*")로 맞춰 SUMIF 와 같은 규칙을 쓴다.
        """
        terms = []
        for key in ("wtb_pl", "wtb_mc"):
            spec = self.cmap.get(key)
            if not spec or spec["sheet"] not in self.wb.sheetnames:
                continue
            lo = min(self._acct_cols(spec))
            sh = SR(spec["sheet"])
            first, last = spec["first_row"], spec.get("last_row") or spec["first_row"]
            terms.append('SUMIF(%s!$%s$%d:$%s$%d,"%s*",%s!$%s$%d:$%s$%d)'
                         % (sh, CL(lo), first, CL(lo), last, account_pattern,
                            sh, CL(spec["col_cur"]), first,
                            CL(spec["col_cur"]), last))
        return ("=" + "+".join(terms)) if terms else None

    def read_net_income(self):
        """당기순이익. 손익계산서의 소계행이므로 명세행 필터를 걸지 않는다.

        read_pl_rows 는 `_is_detail` 로 소계행을 걸러내는데, 당기순이익은 바로 그
        소계행(`=H100-H101`)이다. 여기서 걸러지면 NI 가 0 이 되고 영업활동 전체가
        어긋난다. 그러면서도 검증기는 통과하므로 눈치채기 어렵다.
        """
        spec = self.cmap.get("wtb_pl")
        if not spec or spec["sheet"] not in self.wbv.sheetnames:
            return 0.0
        want = norm_account(spec.get("net_income_account") or "당기순이익")
        wsf, wsv = self.wb[spec["sheet"]], self.wbv[spec["sheet"]]
        last = spec.get("last_row") or wsf.max_row
        for r in range(spec["first_row"], last + 1):
            for c in self._acct_cols(spec):
                if want in norm_account(wsf.cell(row=r, column=c).value):
                    return to_num(wsv.cell(row=r, column=spec["col_cur"]).value)
        self.flag("당기순이익", 0, "규칙 없음",
                  "손익계산서에서 '%s' 행을 못 찾았다. cf_map 의 wtb_pl."
                  "net_income_account 를 확인한다" % want)
        return 0.0

    def net_income_account(self):
        """당기순이익을 받을 자본 계정. 이름은 사전(account_map)의 NI 규칙으로 찾는다.

        재무상태표가 미처분이익잉여금 아래에 「당기순이익(손실)」 행을 따로 두는 회사가
        많다(실습자료 02 도 그렇다). 그 행이 있으면 거기에 붙인다. 이월이익잉여금에 붙이면
        두 행이 서로 반대 금액으로 미설명이 된다.
        """
        for a in self.accounts:
            if a["side"] == "equity" and re.search(r"당기순(이익|손익|손실)", norm_account(a["account"])):
                if abs(a.get("pri") or 0.0) > 0.5:
                    self.flag(a["account"], 0, "성격 확인",
                              "재무상태표의 당기순이익 행에 전기 금액 %s 이 있다. 전기 당기순이익을 "
                              "이월이익잉여금으로 옮긴 것이면 자본 내부 비현금 대체(NC_DR/NC_CR 같은 태그)로 짝을 지어 "
                              "넣는다" % "{:,.0f}".format(a.get("pri") or 0.0))
                return a
        for a in self.accounts:
            if a["side"] != "equity":
                continue
            if (a.get("rule") or {}).get("primary", {}).get("g") == "NI":
                return a
        return None

    def run_engine(self, extra_allocs=None):
        """배분을 파이썬에서 숫자로 끝낸다. 엑셀은 이 결과를 출력만 한다.

        순서에 주의한다. 근거 있는 명시 배분(명세서·원장·키인)을 손익 자동배분보다
        먼저 넣는다. 손익 자동배분은 계정별 잔여 여력을 보고 나눠 붙이는데, 명시
        배분이 뒤에 오면 그 여력을 잘못 계산한다. 감가상각비가 처분자산 누계액
        제거액만큼 어느 계정에도 안 붙는 현상이 이것이다.
        """
        from cf_engine import Engine
        self.pl_rows = self.read_pl_rows()
        eng = Engine(self)
        ni_acc = self.net_income_account()
        ni = self.read_net_income()
        if ni_acc and abs(ni) > 0.5:
            eng.add(ni_acc["account"], "NI", None, ni, "IS",
                    "손익계산서 당기순이익. 이익잉여금 잔여로 잡지 않는다")
        elif abs(ni) > 0.5:
            self.flag("당기순이익", 0, "규칙 없음",
                      "당기순이익을 받을 자본 계정(이익잉여금)을 못 찾았다")
        eng.step2_explicit(extra_allocs or [])
        eng.step1_pl_to_bs(self.pl_rows, self.amap.get("pl_to_bs") or [])
        eng.step4_working_capital()
        # 엔진이 배분을 거부한 이유는 조서에 남아야 한다. 콘솔에만 찍으면
        # 파일을 받은 사람은 왜 비어 있는지 모른다.
        for n in eng.notes:
            self.flag("", 0, "배분 보류", n)
        self.engine = eng
        # 계정별 (그룹 -> [배분]) 색인
        self.eng_by = defaultdict(lambda: defaultdict(list))
        for al in eng.allocs:
            self.eng_by[norm_account(al.account)][al.group].append(al)
        return eng

    def _section_of(self, wtb_row):
        """자산·부채·자본 구분은 규칙이 아니라 정산표의 구획 위치로 정한다."""
        sec = self.cmap["wtb_bs"].get("section_rows") or {}
        best, best_row = None, -1
        for key in ("asset", "liability", "equity"):
            s = sec.get(key)
            if s is not None and s <= wtb_row and s > best_row:
                best, best_row = key, s
        return best

    def fresh_sheet(self, name):
        """동명 시트를 치운 뒤 새 시트를 만든다.
        preserve_existing 이면 기존 시트를 '(기존)' 으로 살려 둔다."""
        if name in self.wb.sheetnames:
            if self.preserve:
                keep = "%s(기존)" % name
                i = 2
                while keep in self.wb.sheetnames:
                    keep = "%s(기존%d)" % (name, i)
                    i += 1
                self.wb[name].title = keep[:31]
                self.preserved.append((name, self.wb[keep[:31]].title))
            else:
                del self.wb[name]
        return self.wb.create_sheet(name)

    def use_tag(self, group, tag):
        if tag and tag not in self.tags[group]:
            self.tags[group].append(tag)

    def ordered_tags(self, group):
        """표시항목을 사전 순서대로 정렬한다. 태그가 등록된 순서(계정 등장 순)로
        두면 공시 현금흐름표에서 차입·상환이 뒤섞여 나온다."""
        ref = self.amap["tag_dictionary"].get(group) or []
        idx = {t: i for i, t in enumerate(ref)}
        return sorted(self.tags[group], key=lambda t: (idx.get(t, 9999), t))

    def flag(self, account, row, kind, note):
        self.flags.append({"account": account, "row": row, "kind": kind,
                           "note": note or ""})

    # ------------------------------------------------------------ WTB 읽기
    def read_wtb(self):
        spec = self.cmap["wtb_bs"]
        wsf = self.wb[spec["sheet"]]
        wsv = self.wbv[spec["sheet"]]
        first = spec["first_row"]
        last = spec.get("last_row") or wsf.max_row
        detail = spec.get("detail_rows")
        adr, acr = spec.get("col_adj_dr"), spec.get("col_adj_cr")
        TERM = ("자본총계", "부채및자본총계", "부채와자본총계", "자본과부채총계")

        for r in range(first, last + 1):
            acc = norm_account(wsf.cell(row=r, column=spec["col_account"]).value)
            if not acc:
                continue
            if acc in TERM:
                break
            if detail is not None:
                if r not in detail:
                    continue
            elif not _is_detail(wsf.cell(row=r, column=spec["col_cur"]).value, r):
                # 당기 칸이 숫자처럼 보이는 문자열('(-)1,234', '-')이나 오류 표기면 명세행이
                # 통째로 빠진다. 조용히 건너뛰지 않고 자리를 남긴다
                _raw = wsf.cell(row=r, column=spec["col_cur"]).value
                if isinstance(_raw, str) and _raw.strip() and not _raw.startswith("=") \
                        and (parse_num(_raw) is not None or _raw.strip().startswith("#")):
                    self.bad_cells.append({"sheet": spec["sheet"],
                                           "cell": "%s%d" % (CL(spec["col_cur"]), r),
                                           "account": acc, "value": _raw,
                                           "readable": parse_num(_raw) is not None})
                continue
            conv = 0.0
            if adr and acr:
                conv = to_num(wsv.cell(row=r, column=adr).value) \
                    - to_num(wsv.cell(row=r, column=acr).value)
            self.accounts.append({
                "wtb_row": r, "account": acc,
                "side": self._section_of(r),
                "is_cash": self.is_cash(acc),
                "overdraft": self.is_overdraft(acc),
                "conv": conv,
                "cur": to_num(wsv.cell(row=r, column=spec["col_cur"]).value),
                "pri": to_num(wsv.cell(row=r, column=spec["col_pri"]).value),
                "rule": self.rule_of(acc),
            })
            # 잔액 칸이 문자열이면(숫자처럼 보여도) 산출 엑셀의 수식이 #VALUE! 가 되고, 못 읽는
            # 표기(#REF! 등)는 0 으로 들어간다. 어느 칸인지 모아 두고 cf_run 이 멈춘다
            for _c in (spec["col_cur"], spec["col_pri"]):
                _v = wsv.cell(row=r, column=_c).value
                if isinstance(_v, str) and _v.strip():
                    self.bad_cells.append({"sheet": spec["sheet"], "cell": "%s%d" % (CL(_c), r),
                                           "account": acc, "value": _v,
                                           "readable": parse_num(_v) is not None})
            # 같은 계정명이 두 번 나오면(유형 건설중인자산 / 무형 건설중인자산)
            # 배분이 한 바구니로 섞여 검증이 깨진다. 행 번호를 붙여 구분한다.
            dup = [x for x in self.accounts[:-1]
                   if norm_account(x["account"]) == norm_account(acc)]
            if dup:
                self.accounts[-1]["account"] = "%s (%d행)" % (acc, r)
                self.flag(self.accounts[-1]["account"], r, "동명 계정",
                          "계정과목이 %d행과 중복돼 행 번호를 붙였다. 배분할 때 "
                          "이 이름을 쓴다" % dup[-1]["wtb_row"])

            # 사전에 없는 계정도 여기서 추정 규칙을 붙인다. 엔진이 규칙 없는
            # 계정을 만나면 운전자본이 뻔한 것까지 미설명으로 떨어뜨린다.
            # 회사가 바뀌면 사전에 없는 계정이 늘 나오므로 여기가 범용성의 관문이다.
            if self.accounts[-1]["rule"] is None:
                last = self.accounts[-1]
                if last["side"] == "asset" and not last["is_cash"] and self.cash_excluded(acc):
                    # 사전의 현금 제외 목록(사용제한예금·질권설정예금 등)은 현금이 아니라고 이미 정했다.
                    # 묻지 않고 사전 note 대로 투자활동(금융상품)으로 추정한다
                    last["rule"] = self.excluded_deposit_rule(acc)
                else:
                    last["rule"] = self.fallback_rule(acc, last["side"])
                if last["side"] == "asset" and not last["is_cash"] \
                        and not self.cash_excluded(acc) and self.looks_like_deposit(acc):
                    # 현금및현금성자산인지 금융상품인지 이름만으로는 모른다. 추정하지 않고 묻는다
                    last["cash_question"] = True
                    self.flag(last["account"], r, "현금 여부 확인",
                              "예금성 이름인데 현금 목록에도 제외 목록에도 없다. 현금및현금성자산이면 "
                              "cf_map.json 의 cash_accounts 에 이름을 적고, 금융상품이면 cf_alloc.json 에 "
                              "투자활동 배분을 적는다")
        if not self.accounts:
            raise SystemExit("WTB-BS 에서 계정 명세행을 하나도 찾지 못했다. "
                             "cf_map.json 의 first_row/last_row/detail_rows 확인.")
        return self.accounts

    # ------------------------------------------------------------ CF검증
    def build_cfcheck(self):
        if self.engine is None:
            raise SystemExit("run_engine() 을 먼저 돌려야 한다. 엑셀은 엔진 결과를 "
                             "출력하는 역할이고, 배분을 엑셀에서 다시 하지 않는다.")
        ws = self.fresh_sheet(self.SN["check"])
        spec = self.cmap["wtb_bs"]
        sh = SR(spec["sheet"])
        cur_col, pri_col = CL(spec["col_cur"]), CL(spec["col_pri"])

        st(ws, 2, 1, self.meta.get("entity", ""), bold=True, border=False)
        st(ws, 3, 1, self.SN["check"], bold=True, border=False)
        st(ws, 4, 1, "A: %s" % self.meta.get("cur_end", ""), border=False)

        groups = [("REV", "영업활동"), ("INV_OUT", "투자활동"),
                  ("FIN_OUT", "재무활동")]
        if self.has_merger:
            groups.append(("MERGE", "합병으로 인한 변동"))
        else:
            groups.append(("ADJ", "조정분개"))
        groups.append(("NC_DR", "비현금거래"))
        for g, lab in groups:
            c = self.COL[g][0] or self.COL[g][1]
            st(ws, ROW_GROUP, c, lab, bold=True, fill=COLOR["info"], align="center")

        for c, v in ((C_ACC, "계정과목"), (C_CUR, self.meta.get("cur_end", "당기말")),
                     (C_PRI, self.meta.get("pri_end", "전기말")),
                     (C_DIF, "차이"), (C_CHK, "검증")):
            header(ws, ROW_HEAD, c, v)
        for g, (tc, ac) in self.COL.items():
            lab = self.amap["columns"][g]["label"]
            if tc:
                header(ws, ROW_HEAD, tc, lab)
                header(ws, ROW_HEAD, ac, "금액")
            else:
                header(ws, ROW_HEAD, ac, lab)

        r = ROW_FIRST
        for a in self.accounts:
            a["cf_row"] = r
            st(ws, r, C_ACC, a["account"])
            st(ws, r, C_CUR, "=%s!%s%d" % (sh, cur_col, a["wtb_row"]), num=True)
            st(ws, r, C_PRI, "=%s!%s%d" % (sh, pri_col, a["wtb_row"]), num=True)
            # E 는 차변측 증감. 자산은 C-D, 부채·자본은 D-C 로 부호를 뒤집는다.
            diff = ("=%s-%s" % (A(C_CUR, r), A(C_PRI, r))) if a["side"] == "asset" \
                else ("=%s-%s" % (A(C_PRI, r), A(C_CUR, r)))
            st(ws, r, C_DIF, diff, num=True)

            for g, (tc, ac) in self.COL.items():
                if tc:
                    st(ws, r, tc, None)
                st(ws, r, ac, None, num=True)

            if a["is_cash"]:
                st(ws, r, C_CHK, None, fill=COLOR["info"])
                if "외화" in a["account"]:
                    self._put_tag(ws, r, "REV", "외화환산이익", keyin=True)
                    self._put_tag(ws, r, "EXP", "외화환산손실", keyin=True)
                    self.fx_cells.append(r)
                if a["overdraft"]:
                    self.flag(a["account"], r, "당좌차월",
                              "금융기관 요구에 의해 즉시 상환해야 하는 것이면 "
                              "현금및현금성자산의 차감 항목으로 반영")
                r += 1
                continue

            rule = a["rule"] or {}
            if rule.get("fallback"):
                if abs(a["cur"] - a["pri"]) > 0.5:
                    self.flag(a["account"], r, "추정 분류",
                              "%s -> %s. %s" % (
                                  self.amap["columns"][rule["primary"]["g"]]["label"],
                                  rule["primary"].get("t") or "당기순이익",
                                  rule["note"]))
            extra = self._write_allocs(ws, r, a)
            a["cf_span"] = 1 + extra
            moved = abs(a["cur"] - a["pri"]) > 0.5
            if rule.get("gross") and moved:
                self.flag(a["account"], r, "총액 표시",
                          "취득·처분(차입·상환)을 각각 총액으로 갈랐는지 확인")
            if rule.get("review") and moved:
                self.flag(a["account"], r, "성격 확인", rule.get("note", ""))
            if rule.get("lease"):
                self.lease_rows.append((a["account"], r, a["conv"]))
            if rule.get("db"):
                self.db_rows.append((a["account"], r, a["conv"]))
            # 태그를 가르느라 늘어난 행까지 한 검증식에 넣는다. 그 행들은 이 계정의
            # 배분이지 별개 계정이 아니다. 범위를 안 늘리면 가른 만큼 차이가 뜬다.
            st(ws, r, C_CHK, "=SUM(%s:%s,%s)"
               % (A(7, r), A(self.LAST_COL, r + extra), A(C_DIF, r)),
               num=True, fill=COLOR["check"])
            r += 1 + extra

        self.row_total = r
        st(ws, r, C_ACC, "합계", bold=True, fill=COLOR["calc"])
        for c in (C_CUR, C_PRI, C_DIF):
            st(ws, r, c, "=SUM(%s:%s)" % (A(c, ROW_FIRST), A(c, r - 1)),
               num=True, bold=True, fill=COLOR["calc"])
        for g, (tc, ac) in self.COL.items():
            st(ws, r, ac, "=SUM(%s:%s)" % (A(ac, ROW_FIRST), A(ac, r - 1)),
               num=True, bold=True, fill=COLOR["calc"])
        st(ws, r, C_CHK, "=SUM(%s:%s)" % (A(C_CHK, ROW_FIRST), A(C_CHK, r - 1)),
           num=True, bold=True, fill=COLOR["check"])
        st(ws, r + 1, C_ACC, "차이 (0 이어야 함) 차변측 증감 합계", bold=True,
           fill=COLOR["check"])
        st(ws, r + 1, C_DIF, "=%s" % A(C_DIF, r), num=True, bold=True,
           fill=COLOR["check"])

        self._balance_block(ws, r + 3)
        self._summary_block(ws, self.row_bal + 2, sh)
        self._operating_note_block(ws, self.row_sum_end + 3)
        self._plmc_block(ws, self.row_opnote_end + 2)
        self._invfin_detail_block(ws, self.row_plmc_end + 2)
        self._rollforward_block(ws, self.row_detail_end + 1)
        self._lease_block(ws, self.row_rf_end + 1)
        self._conversion_block(ws, self.row_lease_end + 3)
        self._direct_block(ws, self.row_conv_end + 3)
        self._keyin_register(ws, self.row_direct_end + 2)
        self._side_blocks(ws)

        # 총괄표는 태깅표 아래에서 B~J 를 재사용한다. 폭을 숫자에도 맞게 잡는다.
        widths = [3, 46, 18, 18, 18, 17]
        for g, (tc, ac) in self.COL.items():
            widths += [24, 17] if tc else [17]
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "C7"
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[CL(i)].width = w
        ws.auto_filter.ref = "B%d:%s%d" % (ROW_HEAD, CL(self.LAST_COL),
                                           self.row_total - 1)
        self.ws_check = ws
        return ws

    # 현금흐름표에 실제로 나타나는 그룹. 여기서 태그가 갈리면 행을 늘려 가른다.
    # 비현금(NC)·합병(MERGE)·조정(ADJ) 은 공시 줄이 없으므로 합쳐도 무해하다.
    SPLIT_GROUPS = ("DIR", "REV", "EXP", "WC",
                    "INV_OUT", "INV_IN", "FIN_OUT", "FIN_IN")

    def gref(self, g, a):
        """계정의 그룹 금액 셀 참조. 태그를 가르느라 행이 늘어난 계정은 범위를 더한다.

        한 계정 = 한 행이라는 가정이 여기서 깨진다. 늘어난 행을 빼고 참조하면
        주석·총괄표가 가른 만큼 모자라고, 그것이 '미설명 차이' 로 나타난다.
        """
        ac = self.COL[g][1]
        r0 = a["cf_row"]
        n = a.get("cf_span", 1)
        return A(ac, r0) if n <= 1 else "SUM(%s:%s)" % (A(ac, r0), A(ac, r0 + n - 1))

    # ------------------------------------------------------------ 배분 출력
    def _write_allocs(self, ws, r, a):
        """엔진이 계산한 배분을 태깅표 한 행에 쓴다.

        plug 로 방향을 추측하지 않는다. 엔진이 근거를 갖고 배분한 것만 쓰고,
        설명되지 않은 잔액은 빈 칸으로 남겨 검증 열이 0 이 아니게 둔다. 빈 칸은
        '아직 모른다'는 뜻이고, 그것이 틀린 숫자보다 낫다.

        셀에 무엇을 쓰는가
            근거 배분(명세서·원장·키인·손익)  숫자. 엔진 결과 그대로다
            잔여(운전자본 등)                 수식 `=-차이-(나머지 칸)`
        잔여만 수식으로 두는 이유는, 회계사가 엑셀에서 근거 배분 숫자를 고치면
        운전자본이 따라 움직여 검증 열이 계속 0 을 유지하게 하려는 것이다.
        """
        allocs = self.eng_by.get(norm_account(a["account"]), {})
        a["slot_tags"] = {}
        a["eng_amt"] = {}
        a["alloc_src"] = {}
        a["plug_group"] = None
        plug_g = None
        fixed_cells = []
        extra = 0                   # 태그를 가르느라 늘린 행 수

        for g, items in allocs.items():
            if g not in self.COL:
                continue
            amt = sum(x.amount for x in items)
            tag = next((x.tag for x in items if x.tag), None)
            a["slot_tags"][g] = tag
            a["eng_amt"][g] = amt
            srcs = {x.source for x in items}
            a["alloc_src"][g] = srcs
            if srcs == {"잔여"}:
                plug_g = g                  # 수식은 나머지 칸을 다 쓴 뒤에 건다
                continue
            tc, ac = self.COL[g]
            keyed = bool(srcs & {"명세서", "원장", "키인"})
            fill = COLOR["keyin"] if keyed else COLOR["calc"]
            per_tag = OrderedDict()
            for x in items:
                k = x.tag or ""
                per_tag[k] = per_tag.get(k, 0.0) + x.amount
            parts = sorted(per_tag.items(), key=lambda kv: -abs(kv[1]))
            # 현금흐름표에 실제로 나타나는 그룹은 태그가 갈리면 행을 늘려 가른다.
            # 한 칸에 합치면 공시 SUMIFS 가 합쳐진 쪽 태그로 전액을 몰아 그 줄이
            # 통째로 틀린다. 검증은 계정 항등식만 보므로 그대로 통과한다.
            split = g in self.SPLIT_GROUPS and len(parts) > 1
            if split:
                a.setdefault("split_groups", set()).add(g)
            if not split:
                parts = [(tag, amt)]
            for i, (t, v) in enumerate(parts):
                rr = r + i
                if tc and t:
                    st(ws, rr, tc, t)
                    self.use_tag(g, t)
                # 워크북 안에서 검증되는 값은 숫자를 박지 않고 그 시트를 참조한다.
                # 당기순이익을 숫자로 두면 정산표 손익이 바뀌어도 조서가 안 따라오고,
                # 받은 사람은 어디서 온 숫자인지 확인할 방법이 없다.
                val = None
                if i == 0 and g == "NI" and srcs == {"IS"}:
                    val = self.net_income_ref()
                if val is None:
                    val = v
                st(ws, rr, ac, val, num=True, fill=fill)
                fixed_cells.append(A(ac, rr))
                extra = max(extra, i)
            # 비현금 열은 공시에 안 나타나므로 가르지 않는다. 대신 남긴다.
            if not split and len(per_tag) > 1:
                self.flag(a["account"], r, "태그 병합",
                          "%s 열에 %s 가 한 칸으로 합쳐졌다 (%s). 공시 표시항목이 "
                          "갈려야 하면 계정 행을 나눠야 한다"
                          % (self.amap["columns"][g]["label"],
                             " + ".join(sorted(k for k in per_tag if k)),
                             ", ".join("%s %s" % (k, f"{v:,.0f}")
                                       for k, v in per_tag.items() if k)))

        if plug_g:
            tag = a["slot_tags"].get(plug_g)
            f = "=-%s" % A(C_DIF, r)
            if fixed_cells:
                f += "-(%s)" % "+".join(fixed_cells)
            self._put_tag(ws, r, plug_g, tag, formula=f)
            a["plug_group"] = plug_g

        for i in range(1, extra + 1):
            st(ws, r + i, C_ACC, "  ↳ %s (태그 분할)" % a["account"])

        # 설명되지 않은 잔액. 이름을 찍어 두고 어디에도 넣지 않는다.
        resid = self.engine.residual(a)
        a["unexplained"] = resid if abs(resid) > 0.5 else 0.0
        if a["unexplained"]:
            self._red_if_nonzero(ws, A(C_CHK, r))
            self.flag(a["account"], r, "미설명 잔액",
                      "%s 이 배분되지 않았다. 명세서·원장에서 거래유형을 확인해 "
                      "총괄표에 키인한다. 근거 없이 취득·처분에 넣으면 현금흐름표가 "
                      "거짓으로 완성된다" % f"{resid:,.0f}")
        return extra

    @staticmethod
    def _acct_cols(spec):
        """계정명이 들어 있는 열 목록. 대분류·중분류·세부계정이 나뉜 정산표에서는
        `법인세비용(수익)`·`당기순이익(손실)` 처럼 상위 열에만 있는 계정이 있다."""
        lo = spec.get("col_account_from", spec["col_account"])
        return list(range(min(lo, spec["col_account"]), spec["col_account"] + 1))

    def _put_tag(self, ws, r, group, tag, *, keyin=False, formula=None):
        tc, ac = self.COL[group]
        if tc and tag:
            st(ws, r, tc, tag, fill=(COLOR["keyin"] if keyin else None))
            self.use_tag(group, tag)
        if formula is not None:
            st(ws, r, ac, formula, num=True, fill=COLOR["calc"])
            return None
        st(ws, r, ac, 0, num=True, fill=COLOR["keyin"])
        return A(ac, r)

    # ------------------------------------------------------------ 대차검증
    def _balance_block(self, ws, r):
        st(ws, r, C_ACC, "<대차검증>", bold=True, fill=COLOR["info"])
        st(ws, r, C_CUR, self.meta.get("cur_end", ""), bold=True, fill=COLOR["info"])
        st(ws, r, C_PRI, self.meta.get("pri_end", ""), bold=True, fill=COLOR["info"])
        rows = {}
        for i, (key, lab) in enumerate((("asset", "자산"), ("liability", "부채"),
                                        ("equity", "자본")), start=1):
            rr = r + i
            rows[key] = rr
            st(ws, rr, C_ACC, lab)
            rng = [a["cf_row"] for a in self.accounts if a["side"] == key]
            for c in (C_CUR, C_PRI):
                v = ("=SUM(%s:%s)" % (A(c, min(rng)), A(c, max(rng)))) if rng else 0
                st(ws, rr, c, v, num=True)
        rr = r + 4
        st(ws, rr, C_ACC, "차이 (0 이어야 함) 자산 - 부채 - 자본", bold=True,
           fill=COLOR["check"])
        for c in (C_CUR, C_PRI):
            st(ws, rr, c, "=%s-%s-%s" % (A(c, rows["asset"]),
                                         A(c, rows["liability"]),
                                         A(c, rows["equity"])),
               num=True, bold=True, fill=COLOR["check"])
        self.row_bal = rr

    # ------------------------------------------------------------ 요약 CF
    def _summary_block(self, ws, r, sh):
        t = self.row_total
        spec = self.cmap["wtb_bs"]
        cash_sub = spec.get("cash_subtotal_row")
        cur_col, pri_col = CL(spec["col_cur"]), CL(spec["col_pri"])
        dir_tag, dir_amt = self.COL["DIR"]

        st(ws, r, C_ACC, "요약 CF", bold=True, fill=COLOR["info"])
        r += 1
        self.sum_rows = {}

        def line(label, formula, *, bold=False, fill=None):
            nonlocal r
            st(ws, r, C_ACC, label, bold=bold, fill=fill)
            st(ws, r, C_CUR, formula, num=True, bold=bold, fill=fill)
            self.sum_rows[label] = r
            r += 1
            return r - 1

        op_first = r
        op_row = line("영업활동으로 인한 현금흐름", None, bold=True, fill=COLOR["calc"])
        # 태깅표 NI 열이 이미 손익계산서를 직접 참조한다. 여기서는 그 합계를 쓴다.
        line("당기순이익", "=%s" % A(self.COL["NI"][1], t))
        line("비용가산", "=%s" % A(self.COL["EXP"][1], t))
        line("수익차감", "=%s" % A(self.COL["REV"][1], t))
        line("자산부채변동", "=%s" % A(self.COL["WC"][1], t))
        if self.direct_on:
            # 사전의 줄 이름('이자의 수취')과 회사가 고정한 표시 양식의 줄 이름
            # ('이자수익의 수취')은 다르다. 라벨을 SUMIFS 조건으로 쓰면 이름이
            # 어긋나는 순간 0 이 잡히고, 3활동 합계는 그대로 맞아서 눈치채기
            # 어렵다. 실제로 쓰인 태그를 갈래로 접어 배정한다.
            def sumifs(tg):
                return ('SUMIFS($%s$%d:$%s$%d,$%s$%d:$%s$%d,"%s")'
                        % (CL(dir_amt), ROW_FIRST, CL(dir_amt), t - 1,
                           CL(dir_tag), ROW_FIRST, CL(dir_tag), t - 1, tg))
            used = list(self.tags.get("DIR") or [])
            for d in self.policy["direct_lines"]:
                mine = [x for x in used if _direct_key(x) == _direct_key(d)]
                lab = mine[0] if len(mine) == 1 else d
                f = "=" + "+".join(sumifs(x) for x in (mine or [d]))
                # 라벨이 회사 양식 이름으로 바뀌어도 뒤 블록들이 사전 이름으로
                # 이 행을 찾을 수 있어야 한다. 두 이름 모두 등록한다.
                self.sum_rows[d] = line(lab, f)
            orphan = [x for x in used
                      if not any(_direct_key(x) == _direct_key(d)
                                 for d in self.policy["direct_lines"])]
            # 정책 목록에 없는 직접법 태그도 영업활동 합계에는 들어간다. 공시용(CF) 가 같은 줄을
            # 싣도록 기록해 둔다(빠뜨리면 공시용 영업활동이 CF검증과 달라진다)
            self.orphan_dir = []
            for x in orphan:
                self.flag(x, 0, "직접법 줄 없음",
                          "DIR 태그 '%s' 가 회계정책의 직접법 줄 어디에도 안 접힌다. "
                          "영업활동에 별도 줄로 넣었다. 정책과 배분이 맞는지 본다" % x)
                line(x, "=" + sumifs(x))
                self.orphan_dir.append(x)
        ws.cell(row=op_row, column=C_CUR).value = \
            "=SUM(%s:%s)" % (A(C_CUR, op_first + 1), A(C_CUR, r - 1))

        inv_row = line("투자활동으로 인한 현금흐름", None, bold=True, fill=COLOR["calc"])
        line("유입", "=%s" % A(self.COL["INV_IN"][1], t))
        line("유출", "=%s" % A(self.COL["INV_OUT"][1], t))
        ws.cell(row=inv_row, column=C_CUR).value = \
            "=SUM(%s:%s)" % (A(C_CUR, inv_row + 1), A(C_CUR, inv_row + 2))

        fin_row = line("재무활동으로 인한 현금흐름", None, bold=True, fill=COLOR["calc"])
        line("유입", "=%s" % A(self.COL["FIN_IN"][1], t))
        line("유출", "=%s" % A(self.COL["FIN_OUT"][1], t))
        ws.cell(row=fin_row, column=C_CUR).value = \
            "=SUM(%s:%s)" % (A(C_CUR, fin_row + 1), A(C_CUR, fin_row + 2))

        parts = []
        if "FX" in self.COL:                 # FX 그룹으로 배분한 것
            parts.append(A(self.COL["FX"][1], t))
        if self.fx_cells:                    # 외화 계정에 키인한 것
            parts.append("-(%s)" % "+".join(
                "%s+%s" % (A(self.COL["REV"][1], x), A(self.COL["EXP"][1], x))
                for x in self.fx_cells))
        fx = ("=" + "+".join(parts)) if parts else 0
        fx_row = line("환율변동으로인한증감", fx)
        st(ws, fx_row, C_CHK, scrub("K-IFRS 1007.28. 3활동과 구분해 별도 표시하는 "
                                    "제4의 라인"), border=False)

        inc_row = line("현금및현금성자산의증가(감소)",
                       "=%s+%s+%s+%s" % (A(C_CUR, op_row), A(C_CUR, inv_row),
                                         A(C_CUR, fin_row), A(C_CUR, fx_row)),
                       bold=True)
        st(ws, r, C_ACC, "중단영업으로 인한 순현금흐름")
        st(ws, r, C_CUR, 0, num=True, fill=COLOR["keyin"])
        self.sum_rows["중단영업으로 인한 순현금흐름"] = r
        r += 1
        cash_rows = [a["wtb_row"] for a in self.accounts if a.get("is_cash")]
        if cash_sub:
            beg_f = "=%s!%s%d" % (sh, pri_col, cash_sub)
            end_ref = "%s!%s%d" % (sh, cur_col, cash_sub)
        elif cash_rows:
            # 소계 행이 없으면 현금 계정 행을 더한다. 0 으로 두면 기초현금이 빠진 채
            # 3활동 합계만 맞아 검증을 통과해 버린다 (실습자료 02 로 정산표를 짜면 소계 행이 없다)
            beg_f = "=" + "+".join("%s!%s%d" % (sh, pri_col, x) for x in cash_rows)
            end_ref = "(" + "+".join("%s!%s%d" % (sh, cur_col, x) for x in cash_rows) + ")"
        else:
            beg_f, end_ref = 0, None
            # 이게 없으면 기초현금이 0 으로 들어가고 기말현금 대사가 통째로
            # 무력해진다. 그런데도 3활동 합계는 맞아서 검증은 통과한다.
            self.flag("기초 현금및현금성자산", 0, "기초현금 미연결",
                      "cf_map 의 wtb_bs.cash_subtotal_row 가 없고 현금 계정도 못 찾았다. 정산표에서 "
                      "현금및현금성자산 소계 행 번호를 넣어야 기초·기말 현금이 "
                      "정산표와 대사된다. 지금은 0 으로 들어가 대사가 무력하다")
        beg = line("기초 현금및현금성자산", beg_f)
        end = line("기말 현금및현금성자산",
                   "=SUM(%s:%s)" % (A(C_CUR, inc_row), A(C_CUR, beg)), bold=True)
        st(ws, r, C_ACC, "차이 (0 이어야 함) 기말 현금및현금성자산 - 정산표 잔액",
           bold=True, fill=COLOR["check"])
        st(ws, r, C_CUR, ("=%s-%s" % (A(C_CUR, end), end_ref)) if end_ref else 0,
           num=True, bold=True, fill=COLOR["check"])
        self._red_if_nonzero(ws, A(C_CUR, r))
        r += 1
        # 위 차이가 0 이 아니면 원인은 거의 항상 이것이다. 원인을 숫자로 못박는다.
        st(ws, r, C_ACC, "원인: 총괄표 미기입 잔액 (기타 변동 합계)", bold=True,
           fill=COLOR["review"])
        st(ws, r, C_CUR, "=-%s" % A(self.COL["ADJ"][1], t), num=True, bold=True,
           fill=COLOR["review"])
        st(ws, r, C_CHK, scrub("총괄표의 '기타 변동' 열에 남아 있는 미분해 증감이다. "
                               "이만큼 현금흐름표가 아직 미완성이다. 총괄표를 채우면 "
                               "0 이 되고 위 차이도 0 이 된다."), wrap=True,
           border=False)
        self._red_if_nonzero(ws, A(C_CUR, r))
        self.row_unexplained = r
        self.row_sum_end = r
        self.row_op, self.row_inv, self.row_fin = op_row, inv_row, fin_row
        self.row_fx, self.row_end_cash = fx_row, end

    # ------------------------------------------------------------ 주석(1) 원천
    def _operating_note_block(self, ws, r):
        t = self.row_total
        st(ws, r, C_ACC, "영업창출현금흐름 (For 주석)", bold=True, fill=COLOR["info"])
        r += 1
        self.note_rows = {}
        start = r

        def put(label, formula, *, bold=False):
            nonlocal r
            st(ws, r, C_ACC, label, bold=bold)
            st(ws, r, C_CUR, formula, num=True, bold=bold)
            self.note_rows[label] = r
            r += 1
            return r - 1

        def sumifs(g):
            tc, ac = self.COL[g]
            return "=SUMIFS($%s$%d:$%s$%d,$%s$%d:$%s$%d,%s)" \
                % (CL(ac), ROW_FIRST, CL(ac), t - 1,
                   CL(tc), ROW_FIRST, CL(tc), t - 1, A(C_ACC, r))

        ni = put("1.당기순이익", "=%s" % A(C_CUR, self.sum_rows["당기순이익"]), bold=True)
        heads = []
        for title, g, chk in (("2.현금의 유출이 없는 비용등의 가산", "EXP", "비용가산"),
                              ("3.현금의 유입이 없는 수익등의 차감", "REV", "수익차감"),
                              ("4.영업활동으로인한자산부채의변동", "WC", "자산부채변동")):
            h = put(title, None, bold=True)
            for tag in self.ordered_tags(g):
                put(tag, sumifs(g))
            ws.cell(row=h, column=C_CUR).value = \
                "=SUM(%s:%s)" % (A(C_CUR, h + 1), A(C_CUR, r - 1))
            st(ws, h, C_CHK, "=%s-%s" % (A(C_CUR, h), A(C_CUR, self.sum_rows[chk])),
               num=True, fill=COLOR["check"])
            heads.append(h)

        tot = put("영업창출현금흐름", "=%s+%s+%s+%s"
                  % (A(C_CUR, ni), A(C_CUR, heads[0]), A(C_CUR, heads[1]),
                     A(C_CUR, heads[2])), bold=True)
        st(ws, tot, C_CHK, "=%s-SUM(%s:%s)"
           % (A(C_CUR, tot), A(C_CUR, self.sum_rows["당기순이익"]),
              A(C_CUR, self.sum_rows["자산부채변동"])),
           num=True, fill=COLOR["check"])
        self.note_block = (start, tot)
        self.row_opnote_end = r

    # ------------------------------------------- 조정액 vs 손익계산서·제조원가 검증
    def _oci_start_row(self, spec):
        """당기순이익 행. 그 아래는 기타포괄손익이라 손익 대사에서 뺀다."""
        if not spec or spec["sheet"] not in self.wbv.sheetnames:
            return None
        want = norm_account(spec.get("net_income_account") or "당기순이익")
        wsf = self.wb[spec["sheet"]]
        for rr in range(spec["first_row"],
                        (spec.get("last_row") or wsf.max_row) + 1):
            for c in self._acct_cols(spec):
                if want in norm_account(wsf.cell(row=rr, column=c).value):
                    return rr
        return None

    def _pl_only_sum(self, spec, prefix):
        """손익 시트의 명세행만 접두 일치 합계. **당기순이익 아래는 뺀다.**

        기타포괄손익 구간을 안 빼면 `지분법이익*` 이 `지분법이익잉여금변동` 까지
        먹어서 없는 차이가 생긴다. 소계행은 `_is_detail` 이 이미 거른다.
        """
        if not spec or spec["sheet"] not in self.wbv.sheetnames:
            return 0
        want = norm_account(prefix)
        if not want:
            return 0
        wsf, wsv = self.wb[spec["sheet"]], self.wbv[spec["sheet"]]
        last = spec.get("last_row") or wsf.max_row
        ni_row = self._oci_start_row(spec)
        if ni_row:
            last = min(last, ni_row - 1)
        tot = 0.0
        for rr in range(spec["first_row"], last + 1):
            acc = ""
            for c in reversed(self._acct_cols(spec)):
                acc = norm_account(wsf.cell(row=rr, column=c).value)
                if acc:
                    break
            if not acc or not acc.startswith(want):
                continue
            if not _is_detail(wsf.cell(row=rr, column=spec["col_cur"]).value, rr):
                continue
            tot += to_num(wsv.cell(row=rr, column=spec["col_cur"]).value)
        return tot

    def tag_pl_prefixes(self, tag):
        """이 CF 태그로 묶이는 손익 계정명 접두 목록.

        태그 하나가 여러 손익 계정을 묶는다. `감가상각비` 태그에는 손익계산서의
        `감가상각비` 와 `유휴자산감가상각비` 가 같이 들어가고, `이자비용` 태그에는
        `이자비용` 과 `리스이자비용` 이 들어간다. 사전(account_map 의 pl_to_bs)이
        이 관계를 이미 갖고 있으므로 코드에 이름을 박지 않고 거기서 만든다.

        접두가 서로 포함되면 짧은 쪽만 남긴다. `퇴직급여` 와 `퇴직급여(일반)` 을
        둘 다 세면 이중계상된다.
        """
        want = [norm_account(tag)]
        for m in (self.amap.get("pl_to_bs") or []):
            if norm_account(m.get("tag") or m["pl"]) == norm_account(tag):
                want.append(norm_account(m["pl"]))
        want = [x for x in want if x]
        minimal = []
        for x in sorted(set(want), key=len):
            if not any(x.startswith(y) for y in minimal):
                minimal.append(x)
        return minimal

    def _equity_row_for(self, acc):
        """손익(기타포괄손익) 계정명에 대응하는 자본계정의 CF검증 행.

        `지분법자본변동(OCI)` 처럼 뒤에 표시가 붙는 경우가 있어 양방향 접두로 찾는다.
        """
        a = norm_account(acc)
        best, blen = None, -1
        for x in self.accounts:
            n = norm_account(x["account"])
            if not n or not x.get("cf_row"):
                continue
            if (a.startswith(n) or n.startswith(a)) and len(n) > blen:
                best, blen = x["cf_row"], len(n)
        return best

    def pl_name_is_direct_only(self, acc):
        """이자·배당·법인세처럼 직접법으로 별도 표시할 때만 조정하는 손익인가.

        일반기업회계기준은 이들을 전부 영업활동으로 두므로 간접법에서 조정하지
        않는다. 조정 안 한 것을 '누락'으로 띄우면 영원히 빨강이 남는다.
        """
        a = norm_account(acc)
        best, blen = False, -1
        for m in (self.amap.get("pl_to_bs") or []):
            p = norm_account(m["pl"])
            if p and a.startswith(p) and len(p) > blen:
                best, blen = bool(m.get("direct_only")), len(p)
        return best


    def pl_name_to_tag(self, acc):
        """손익 계정명이 어느 CF 태그로 가는지. 가장 긴 접두 일치를 쓴다.

        사전은 모든 회사에 공통이지만 **표시 양식은 회사마다 다르다.** 어떤 회사는
        사용권자산상각비를 감가상각비 한 줄에 접고, 어떤 회사는 따로 쓴다. 사전이
        내놓은 태그를 회사가 고정한 줄 이름으로 다시 접는 것이 `pl_tag_alias` 다.
        cf_map.json 에 회사별로 둔다. 이것이 없으면 손익 대사가 이름이 달라서
        전부 '조정에 없음' 으로 뜨고, 진짜 누락과 구별이 안 된다.
        """
        a = norm_account(acc)
        best, blen = None, -1
        for m in (self.amap.get("pl_to_bs") or []):
            p = norm_account(m["pl"])
            if p and a.startswith(p) and len(p) > blen:
                best, blen = (m.get("tag") or m["pl"]), len(p)
        return self.pl_tag_alias(best if best is not None else acc) \
            if best is not None else None

    def pl_tag_alias(self, tag):
        """회사가 고정한 표시 양식의 줄 이름으로 접는다. 없으면 그대로 둔다."""
        al = self.cmap.get("pl_tag_alias") or {}
        if not al:
            return tag
        want = norm_account(tag)
        for k, v in al.items():
            if norm_account(k) == want:
                return v
        return tag

    def pl_detail_sum(self, prefix):
        """손익 **명세행**에서만 접두 일치로 더한다.

        엑셀 SUMIF 로 `법인세비용*` 을 걸면 소계행인 `법인세비용차감전순이익(손실)`
        까지 잡혀 26억짜리 유령 차이가 뜬다. read_pl_rows 는 `_is_detail` 로 소계행을
        걸러 두었으므로 그걸 쓴다.
        """
        want = norm_account(prefix)
        if not want:
            return 0.0
        return sum(x["cur"] for x in (self.pl_rows or [])
                   if norm_account(x["account"]).startswith(want))

    def _plmc_block(self, ws, r):
        """CF조정액 = PL(판관) + 제조원가(MC) 검증.

        감가상각비·퇴직급여처럼 판관비와 제조원가에 갈려 있는 항목은 두 곳을 더해야
        손익계산서와 맞는다. 한쪽만 잡으면 조정액이 모자란데 합계는 그럴듯하게 나온다.
        """
        pl = self.cmap.get("wtb_pl")
        mc = self.cmap.get("wtb_mc")
        if not pl:
            self.row_plmc_end = r
            return
        t = self.row_total

        def sumif(spec, crit):
            """계정명이 대분류·중분류·세부계정 어느 열에 있든 잡는다.
            `법인세비용(수익)` 처럼 대분류 열에만 있는 계정을 놓치지 않기 위함이다."""
            if not spec:
                return "0"
            sh = SR(spec["sheet"])
            a0 = spec["first_row"]
            a1 = spec.get("last_row") or 400
            amt = "%s!$%s$%d:$%s$%d" % (sh, CL(spec["col_cur"]), a0,
                                        CL(spec["col_cur"]), a1)
            parts = []
            for c in self._acct_cols(spec):
                parts.append('SUMIF(%s!$%s$%d:$%s$%d,%s&"*",%s)'
                             % (sh, CL(c), a0, CL(c), a1, crit, amt))
            return "+".join(parts)

        st(ws, r, C_ACC, "조정액 검증 (CF조정액 = 손익계산서 + 제조원가)", bold=True,
           fill=COLOR["info"])
        for c in range(C_CUR, C_ACC + 6):
            st(ws, r, c, None, fill=COLOR["info"])
        r += 1
        st(ws, r, C_ACC, scrub("감가상각비·퇴직급여처럼 판관비와 제조원가로 갈리는 "
                               "항목은 두 곳을 더해야 손익계산서와 맞는다. 차이가 "
                               "나면 한쪽을 빠뜨린 것이다."), wrap=True, border=False)
        r += 1
        for i, h in enumerate(("항목", "CF조정액", "손익계산서", "제조원가",
                               "합계", "차이 (0)", "원장 집계", "차이 vs 원장")):
            header(ws, r, C_ACC + i, h)
        self.plmc_header_row = r
        r += 1
        self.plmc_rows = {}
        for grp, label in (("EXP", "[비용가산]"), ("REV", "[수익차감]")):
            if not self.tags[grp]:
                continue
            st(ws, r, C_ACC, label, bold=True, fill=COLOR["calc"])
            for i in range(1, 6):
                st(ws, r, C_ACC + i, None, fill=COLOR["calc"])
            r += 1
            tc, ac = self.COL[grp]
            sign = "" if grp == "EXP" else "-"
            for tag in self.ordered_tags(grp):
                st(ws, r, C_ACC, tag)
                st(ws, r, C_ACC + 1, "=%sSUMIF($%s$%d:$%s$%d,%s,$%s$%d:$%s$%d)"
                   % (sign, CL(tc), ROW_FIRST, CL(tc), t - 1, A(C_ACC, r),
                      CL(ac), ROW_FIRST, CL(ac), t - 1), num=True)
                # 손익계산서 계정명은 태그와 정확히 같지 않다. `법인세비용(수익)`
                # 처럼 뒤에 괄호가 붙고, 대분류 열에만 있는 계정도 있다.
                # 소계행이 섞이지 않게 명세행 합계를 숫자로 쓴다. 수식으로 두면
                # SUMIF 접두 일치가 소계행까지 먹는다.
                pfx = self.tag_pl_prefixes(tag)
                pls = sum(self._pl_only_sum(pl, p) for p in pfx)
                mcs = sum(self._pl_only_sum(mc, p) for p in pfx)
                # 비용 계정의 잔액이 음수면(대손상각비 -1,000,000 처럼 환입) 그
                # 계정은 REV 로 뒤집혀 배분된다. 배분(C열)은 수익 효과를 양수로
                # 담는데 손익계산서 원본은 비용 부호를 그대로 두므로 대사가
                # 영원히 어긋난다. REV 블록에서 손익 합계가 음수면 부호를 맞춘다.
                # 수익 계정이 음수(손실)면 애초에 EXP 로 갔으므로 여기 오지 않는다.
                if grp == "REV" and pls + mcs < 0:
                    pls, mcs = -pls, -mcs
                st(ws, r, C_ACC + 2, pls, num=True)
                st(ws, r, C_ACC + 3, mcs, num=True)
                st(ws, r, C_ACC + 4, "=%s+%s" % (A(C_ACC + 2, r), A(C_ACC + 3, r)),
                   num=True)
                # 손익계산서·제조원가에 대응 계정이 아예 없는 태그가 있다.
                # 재고자산평가손실은 매출원가에 묻혀 있고, 퇴직급여(운용자산분)은
                # 명세서에서 온 이름이다. 이런 것은 '차이' 가 아니므로 대사에서
                # 빼고 사유를 적는다. 차이로 두면 영원히 빨강이 남는다.
                has_pl = abs(self._pl_only_sum(pl, tag)) > 0.5 or                     abs(self._pl_only_sum(mc, tag)) > 0.5 or                     any(abs(self._pl_only_sum(pl, p)) > 0.5 or
                        abs(self._pl_only_sum(mc, p)) > 0.5 for p in pfx)
                if has_pl:
                    st(ws, r, C_ACC + 5,
                       "=%s-%s" % (A(C_ACC + 1, r), A(C_ACC + 4, r)),
                       num=True, fill=COLOR["check"])
                    self._red_if_nonzero(ws, A(C_ACC + 5, r))
                else:
                    st(ws, r, C_ACC + 5, 0, num=True, fill=COLOR["info"])
                    st(ws, r, C_ACC + 8,
                       scrub("손익계산서·제조원가에 같은 이름의 계정이 없다. "
                             "매출원가에 묻혀 있거나 명세서에서 온 태그다. "
                             "대사 대상이 아니다"), wrap=True, border=False)
                # 원장 집계는 extract_ledger.py 가 채운다
                st(ws, r, C_ACC + 6, None, num=True, fill=COLOR["keyin"])
                st(ws, r, C_ACC + 7, "=IF(%s=0,0,%s-%s)"
                   % (A(C_ACC + 6, r), A(C_ACC + 1, r), A(C_ACC + 6, r)),
                   num=True, fill=COLOR["check"])
                self._red_if_nonzero(ws, A(C_ACC + 7, r))
                self.plmc_rows[tag] = r
                r += 1
        st(ws, r, C_ACC, scrub("차이가 0 이 아닌 행은 손익계산서·제조원가 계정명과 "
                               "태그명이 다르거나, 조정액을 한쪽만 잡은 것이다"),
           wrap=True, border=False)
        r += 2
        r = self._pl_population_block(ws, r, pl, mc)
        self.row_plmc_end = r + 1

    # ------------------------------------------ 손익 모집단 역방향 누락 점검
    _NONCASH_HINT = (
        "상각비", "상각", "대손", "충당", "평가", "손상", "처분", "환산",
        "지분법", "이자", "배당금수익", "법인세", "퇴직급여", "종업원급여",
        "보증", "재평가", "폐기", "감액",
    )

    def _pl_rows(self, pl, mc):
        """손익계산서·제조원가의 명세행을 모두 훑는다. (시트, 행, 계정, 금액, OCI여부)

        당기순이익 아래 행은 기타포괄손익이다. 손익조정이 아니라 비현금거래로
        대사해야 한다. 여기서 갈라두지 않으면 지분법자본변동·FVOCI 평가손익이
        '조정 누락' 으로 잘못 뜬다.
        """
        specs = [x for x in (pl, mc) if x]
        oci_from = {}
        if pl and pl["sheet"] in self.wbv.sheetnames:
            want = norm_account(pl.get("net_income_account") or "당기순이익")
            wsf0 = self.wb[pl["sheet"]]
            for rr0 in range(pl["first_row"],
                             (pl.get("last_row") or wsf0.max_row) + 1):
                for c0 in self._acct_cols(pl):
                    if want in norm_account(wsf0.cell(row=rr0, column=c0).value):
                        oci_from[pl["sheet"]] = rr0
                        break
                if pl["sheet"] in oci_from:
                    break
        rows = []
        for spec in specs:
            sh = spec["sheet"]
            if sh not in self.wbv.sheetnames:
                continue
            wsv = self.wbv[sh]
            wsf = self.wb[sh]
            for rr in range(spec["first_row"], (spec.get("last_row")
                                                or wsv.max_row) + 1):
                acc = ""
                for c in reversed(self._acct_cols(spec)):
                    acc = norm_account(wsf.cell(row=rr, column=c).value)
                    if acc:
                        break
                if not acc:
                    continue
                if not _is_detail(wsf.cell(row=rr, column=spec["col_cur"]).value, rr):
                    continue
                amt = to_num(wsv.cell(row=rr, column=spec["col_cur"]).value)
                if abs(amt) < 0.5:
                    continue
                rows.append((sh, rr, acc, amt, rr > oci_from.get(sh, 10 ** 9)))
        return rows

    def pl_population(self):
        """검증기에 넘길 손익 모집단. 태그까지 붙여서 준다.

        **분류 오류를 잡는 유일한 독립 증거다.** 계정별 항등식은 손익조정을
        투자활동으로 옮겨도 그대로 닫히지만, 손익계산서와 대사하면 그 태그의
        합계가 0 이 되어 드러난다.

        태그를 여기서 붙이는 이유는 `cf_verify.py` 에 계정 이름을 한 줄도 두지
        않기 위해서다. 검증기는 숫자만 비교한다.
        """
        pl = self.cmap.get("wtb_pl") or self.cmap.get("pl")
        mc = self.cmap.get("wtb_mc") or self.cmap.get("mc")
        out = []
        for sh, rr, acc, amt, is_oci in self._pl_rows(pl, mc):
            rule = self.rule_of(acc)
            is_adj = bool(rule and rule.get("type") == "is"
                          and rule.get("bucket") in ("손익조정", "별도표시"))
            hinted = any(k in acc for k in self._NONCASH_HINT)
            if not (is_adj or hinted or is_oci):
                continue
            if is_oci:
                continue                      # 기타포괄손익은 비현금거래로 대사한다
            if (not self.direct_on) and self.pl_name_is_direct_only(acc):
                continue                      # 기준상 조정하지 않는 손익
            tag = self.pl_name_to_tag(acc) or self.pl_tag_alias(acc)
            out.append({"account": acc, "sheet": sh, "row": rr,
                        "amount": float(amt), "tag": tag})
        # 같은 태그로 묶이는 계정이 여럿이다. 태그 단위로 합쳐서 준다.
        agg = OrderedDict()
        for x in out:
            a = agg.setdefault(x["tag"], {"tag": x["tag"], "amount": 0.0,
                                          "accounts": []})
            a["amount"] += x["amount"]
            a["accounts"].append("%s(%s!%d)" % (x["account"], x["sheet"], x["row"]))
        return list(agg.values())

    def _pl_population_block(self, ws, r, pl, mc):
        """손익계산서·제조원가를 **모집단**으로 놓고 CF 조정 누락을 잡는다.

        태그 사전에서 출발하면 사전에 없는 항목은 조용히 빠진다. 반대로 손익 계정을
        전부 훑어 비현금·투자재무 귀속 손익인데 조정에 안 잡힌 것을 빨강으로 띄운다.
        """
        rows = self._pl_rows(pl, mc)

        st(ws, r, C_ACC, "손익 모집단 점검 (조정 누락 탐지)", bold=True,
           fill=COLOR["info"])
        for c in range(C_CUR, C_ACC + 6):
            st(ws, r, c, None, fill=COLOR["info"])
        r += 1
        st(ws, r, C_ACC, scrub("손익계산서·제조원가의 모든 계정을 훑는다. 비현금이거나 "
                               "투자·재무에 귀속되는 손익인데 CF 조정에 안 잡혔으면 "
                               "빨강으로 뜬다. 태그 사전에서 출발하면 사전에 없는 "
                               "항목이 조용히 빠지므로 반대 방향으로 한 번 더 본다."),
           wrap=True, border=False)
        r += 1
        for i, h in enumerate(("계정과목", "출처", "금액", "성격", "CF조정액",
                               "미반영 (0이어야 함)")):
            header(ws, r, C_ACC + i, h)
        r += 1
        t = self.row_total
        etc, eac = self.COL["EXP"]
        rtc, rac = self.COL["REV"]
        ntc, nac = self.COL["NC_DR"]
        ctc, cac = self.COL["NC_CR"]
        for sh, rr, acc, amt, is_oci in rows:
            rule = self.rule_of(acc)
            is_adj = bool(rule and rule.get("type") == "is"
                          and rule.get("bucket") in ("손익조정", "별도표시"))
            hinted = any(k in acc for k in self._NONCASH_HINT)
            if not (is_adj or hinted or is_oci):
                continue
            # 손익 계정명이 아니라 그 계정이 가는 **태그**로 대사한다. 계정명으로
            # 찾으면 `유휴자산감가상각비`처럼 태그가 다른 항목이 전부 미반영으로 뜬다.
            key = self.pl_name_to_tag(acc) or self.pl_tag_alias(acc)
            # 기준상 조정하지 않는 손익은 대사 대상에서 뺀다
            skip = ((not self.direct_on)
                    and self.pl_name_is_direct_only(acc))
            st(ws, r, C_ACC, acc)
            st(ws, r, C_ACC + 1, sh, align="center")
            st(ws, r, C_ACC + 2, amt, num=True)
            st(ws, r, C_ACC + 3,
               "기타포괄손익" if is_oci else
               ("기준상 조정 안 함" if skip else
                ("조정 필요" if is_adj else "조정 여부 확인")),
               align="center",
               fill=(COLOR["info"] if (is_oci or skip) else
                     (None if is_adj else COLOR["review"])))
            if is_oci:
                # 기타포괄손익 항목은 손익 태그가 아니라 **같은 이름의 자본계정**
                # 행에서 비현금 열을 본다. 태그명으로 찾으면
                # `보험수리적손익` 이 `보험수리적손익(재측정)` 과 안 맞아 헛돈다.
                cap = self._equity_row_for(acc)
                if cap:
                    st(ws, r, C_ACC + 4, "=%s+%s"
                       % (A(nac, cap), A(cac, cap)), num=True)
                else:
                    st(ws, r, C_ACC + 4, 0, num=True)
                    key = acc
            else:
                st(ws, r, C_ACC + 4,
                   '=SUMIF($%s$%d:$%s$%d,"%s",$%s$%d:$%s$%d)'
                   '-SUMIF($%s$%d:$%s$%d,"%s",$%s$%d:$%s$%d)'
                   % (CL(etc), ROW_FIRST, CL(etc), t - 1, key,
                      CL(eac), ROW_FIRST, CL(eac), t - 1,
                      CL(rtc), ROW_FIRST, CL(rtc), t - 1, key,
                      CL(rac), ROW_FIRST, CL(rac), t - 1), num=True)
            if skip:
                st(ws, r, C_ACC + 5, 0, num=True, fill=COLOR["info"])
                st(ws, r, C_ACC + 6,
                   scrub("일반기업회계기준은 이자·배당·법인세를 영업활동으로 "
                         "규정한다. 간접법에서 별도 조정하지 않으므로 대사 "
                         "대상이 아니다"), wrap=True, border=False)
            else:
                st(ws, r, C_ACC + 5, "=IF(%s=0,%s,0)"
                   % (A(C_ACC + 4, r), A(C_ACC + 2, r)), num=True,
                   fill=COLOR["check"])
            if not skip:
                self._red_if_nonzero(ws, A(C_ACC + 5, r))
                st(ws, r, C_ACC + 6,
                   ("CF 태그: %s" % key) if key != acc else "",
                   wrap=True, border=False)
            r += 1
        st(ws, r, C_ACC, scrub("미반영 열이 빨강이면 그 손익이 CF 조정에 전혀 안 잡힌 "
                               "것이다. 해당 계정의 상대 재무상태표 계정 총괄표에서 "
                               "슬롯을 찾아 금액을 넣는다."), wrap=True, border=False)
        return r + 1

    def _red_if_nonzero(self, ws, ref):
        from openpyxl.formatting.rule import CellIsRule
        from openpyxl.styles import PatternFill, Font
        # 조건부서식(dxf)의 배경은 bgColor 로 줘야 적용된다. fgColor 만 주면 배경이
        # 안 바뀌고 글자색만 흰색이 되어 노랑 바탕에 흰 글씨가 된다.
        ws.conditional_formatting.add(
            ref, CellIsRule(operator="notEqual", formula=["0"],
                            fill=PatternFill(bgColor=COLOR["fail"]),
                            font=Font(name=FONT_NAME, size=FONT_SIZE, bold=True,
                                      color="FFFFFFFF")))

    # ------------------------------------------------------------ 투자·재무 세부
    def _invfin_detail_block(self, ws, r):
        t = self.row_total
        self.detail_rows = {}
        for title, groups, chk in (
                ("투자활동으로 인한 현금흐름", ("INV_OUT", "INV_IN"), self.row_inv),
                ("재무활동으로 인한 현금흐름", ("FIN_OUT", "FIN_IN"), self.row_fin)):
            head = r
            st(ws, r, C_ACC, title, bold=True, fill=COLOR["calc"])
            st(ws, r, C_CUR, None, num=True, bold=True, fill=COLOR["calc"])
            r += 1
            for g in groups:
                tc, ac = self.COL[g]
                for tag in self.ordered_tags(g):
                    st(ws, r, C_ACC, tag)
                    st(ws, r, C_CUR, "=SUMIFS($%s$%d:$%s$%d,$%s$%d:$%s$%d,%s)"
                       % (CL(ac), ROW_FIRST, CL(ac), t - 1,
                          CL(tc), ROW_FIRST, CL(tc), t - 1, A(C_ACC, r)), num=True)
                    self.detail_rows[tag] = (r, g)
                    r += 1
            ws.cell(row=head, column=C_CUR).value = \
                "=SUM(%s:%s)" % (A(C_CUR, head + 1), A(C_CUR, r - 1))
            st(ws, head, C_CHK, "=%s-%s" % (A(C_CUR, head), A(C_CUR, chk)),
               num=True, fill=COLOR["check"])
            r += 1
        self.row_detail_end = r

    # ------------------------------------------------------------ 계정 총괄표
    ROLLFORWARD = [
        # 사용권자산과 리스부채는 유형자산보다 먼저 본다. 뒤에 두면
        # `사용권자산-차량운반구` 가 유형자산의 '차량' 키에 먼저 걸려서
        # 사용권자산이 유형자산 총괄표와 리스 총괄표로 갈라진다.
        # 사용권자산은 유형자산 총괄표에 섞지 않는다. 취득·처분 개념이 다르고
        # (1116.36 은 이자·리스료·재측정으로 움직인다) 섞으면 표가 못 읽힌다.
        ("사용권자산", ("사용권자산",)),
        ("리스부채", ("리스부채",)),
        ("유형자산", ("유형자산", "토지", "건물", "구축물", "기계", "차량", "비품",
                      "공구", "시설", "건설중")),
        ("무형자산", ("무형자산", "영업권", "개발비", "특허", "상표", "소프트웨어",
                      "회원권", "산업재산권", "고객관계", "수주잔고")),
        ("투자부동산", ("투자부동산",)),
        ("금융자산", ("금융상품", "금융자산", "단기매매", "매도가능", "만기보유",
                      "당기손익", "기타포괄손익")),
        ("종속·관계기업투자", ("종속기업", "관계기업", "공동기업", "지분법적용")),
        # 퇴직급여(DB)를 대여금·보증금보다 먼저 본다. `퇴직보험예치금` 은
        # 사외적립자산인데 '예치금' 키에 먼저 걸리면 대여·보증금 총괄표로 간다.
        ("퇴직급여(DB)", ("퇴직", "확정급여", "사외적립", "국민연금전환")),
        ("대여금·보증금", ("대여금", "보증금", "예치금")),
        ("차입금·사채", ("차입금", "사채", "유동성장기부채")),
        ("충당부채", ("충당부채",)),
        ("이연법인세", ("이연법인세",)),
        ("자본", None),          # side == equity
    ]

    # 예전에는 여기서 REQUIRED_SLOTS / assign_required_slots 로 "이 총괄표 그룹에는
    # 감가상각비 슬롯이 있어야 한다"를 미리 열어 두고 사람이 채우게 했다. 이제는
    # 엔진이 손익계산서에서 실제 금액을 읽어 상대 계정에 배정하므로(pl_to_bs),
    # 빈 슬롯을 미리 여는 방식은 쓰지 않는다. 손익에 없는 항목의 슬롯을 열어 두면
    # 채워야 하는 칸인지 원래 없는 항목인지 구분이 안 된다.

    def _rf_group(self, a):
        acc = norm_account(a["account"])
        for label, keys in self.ROLLFORWARD:
            if keys is None:
                if a["side"] == "equity":
                    return label
                continue
            if any(norm_account(k) in acc for k in keys):
                return label
        return None

    # 총괄표 열 구성. 기준서가 요구하는 증감표 양식을 그대로 쓴다.
    # (열 이름, 태그 그룹, 태그 이름). 태그 이름이 None 이면 그 그룹의 어떤 태그든 받는다.
    # 해외 종속기업은 표시통화 환산차이(FX 그룹)가 모든 자산·부채 증감표에 들어온다.
    # 1016.73(5)(아)·1038.118(5)·1007.44B(3). 열이 없으면 '기타 변동'으로 떨어진다.
    RF_SPECS = {
        "장단기금융상품": ("금융상품 증감", [
            ("증가", "INV_OUT", None), ("감소", "INV_IN", None),
            ("평가손익", "REV", None), ("평가손실", "EXP", None),
            ("유동성대체", "NC_CR", None), ("타계정대체", "NC_DR", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None),
        ]),
        "대여금·보증금": ("대여·보증금 증감", [
            ("대여·증가", "INV_OUT", None), ("회수·감소", "INV_IN", None),
            ("유동성대체", "NC_CR", None), ("타계정대체", "NC_DR", None),
            ("상각 (현재가치할인차금)", "REV", "이자수익"),
            ("대손상각비", "EXP", "대손상각비(환입)"),
            ("해외사업환산차이 (표시통화 환산)", "FX", None),
        ]),
        "전환사채": ("전환사채 증감", [
            ("증가 (발행)", "FIN_IN", None), ("감소 (상환)", "FIN_OUT", None),
            ("전환권조정 상각", "EXP", "이자비용"),
            ("대체 (유동성·전환)", "NC_CR", None),
            ("평가손익", "REV", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None),
        ]),
        "유형자산": ("유형자산 증감 (실무 총괄표 / K-IFRS 1016.73(5))", [
            ("취득", "INV_OUT", None),
            ("처분가액", "INV_IN", None),
            ("처분손익", "EXP", "유형자산처분손실"),
            ("처분이익", "REV", "유형자산처분이익"),
            ("상각", "EXP", "감가상각비"),
            ("유휴자산 감가상각", "EXP", "유휴자산감가상각비"),
            ("손상차손", "EXP", "손상차손"),
            ("대체", "NC_DR", None),
            ("차입원가자본화", "MERGE", None),
            ("제각·처분대체", "NC_CR", None),
            ("영업활동 대체 (미지급금 등)", "WC", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None), ("기타 변동", "ADJ", None),
        ]),
        "무형자산": ("K-IFRS 1038.118(5) 무형자산 장부금액 조정", [
            ("취득", "INV_OUT", None),
            ("처분 (대가)", "INV_IN", None),
            ("사업결합 취득", "MERGE", None),
            ("상각", "EXP", "무형자산상각비"),
            ("사용권자산 상각", "EXP", "사용권자산상각비"),
            ("손상차손", "EXP", "손상차손"),
            ("처분손실", "EXP", "무형자산처분손실"),
            ("처분이익", "REV", "무형자산처분이익"),
            ("비현금 증감 (신규 리스·대체)", "NC_CR", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None), ("기타 변동", "ADJ", None),
        ]),
        "투자부동산": ("K-IFRS 1040 투자부동산 조정", [
            ("취득", "INV_OUT", None), ("처분 (대가)", "INV_IN", None),
            ("감가상각", "EXP", "투자부동산감가상각비"),
            ("평가손익", "REV", None), ("해외사업환산차이 (표시통화 환산)", "FX", None), ("기타 변동", "ADJ", None),
        ]),
        # FVOCI 평가차익은 자산 쪽 차변과 자본 쪽 대변이 짝을 이룬다. 대변 열이
        # 없으면 자본계정의 평가차익이 '기타 변동' 으로 떨어진다.
        "금융자산": ("K-IFRS 1109·1107 금융자산 증감", [
            ("취득", "INV_OUT", None), ("처분 (대가)", "INV_IN", None),
            ("평가손실", "EXP", None), ("평가이익", "REV", None),
            ("기타포괄손익 평가 차변", "NC_DR", None),
            ("기타포괄손익 평가 대변", "NC_CR", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None), ("기타 변동", "ADJ", None),
        ]),
        # 1028.10 지분법 장부금액은 취득원가에서 (1) 당기순손익 지분 (2) 수취한
        # 분배액(배당) 차감 (3) 기타포괄손익 지분 으로 움직인다. 손상은 1028.40.
        "종속·관계기업투자": ("K-IFRS 1028.10·40 지분법 적용 투자 조정", [
            ("취득 (유상증자 참여 등)", "INV_OUT", None),
            ("처분 (대가)", "INV_IN", None),
            ("지분법손실 (1028.10)", "EXP", "지분법손실"),
            ("지분법이익 (1028.10)", "REV", "지분법이익"),
            ("손상차손 (1028.40)", "EXP", "손상차손"),
            ("지분법자본변동 OCI 차변 (1028.10)", "NC_DR", None),
            ("지분법자본변동 OCI 대변 (1028.10)", "NC_CR", None),
            ("배당금 수취 (분배액)", "DIR", None),
            ("기타 변동", "ADJ", None),
        ]),
        "대여금·보증금": ("대여·회수 증감", [
            ("대여·증가", "INV_OUT", None), ("회수·감소", "INV_IN", None),
            ("이자수익 (현할차 상각)", "REV", "이자수익"),
            ("대손상각비", "EXP", "대손상각비(환입)"),
            # 현재가치할인차금 인식은 비현금 대체다. 대변 열이 없으면 기타 변동으로
            # 떨어진다. 영업활동 대체(사외적립자산 인출 등)도 열을 둔다.
            ("비현금 대체 차변", "NC_DR", None),
            ("비현금 대체 대변 (현할차 인식 등)", "NC_CR", None),
            ("영업활동 대체", "WC", None),
            ("직접법 (이자 수취)", "DIR", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None), ("기타 변동", "ADJ", None),
        ]),
        "차입금·사채": ("K-IFRS 1007.44B 재무활동 부채 변동", [
            ("차입·발행", "FIN_IN", None), ("상환", "FIN_OUT", None),
            ("사업결합 취득", "MERGE", None),
            ("환율변동효과", "REV", "외화환산이익"),
            ("환율변동효과 (손실)", "EXP", "외화환산손실"),
            ("이자비용 (상각)", "EXP", "이자비용"),
            ("유동성 대체 등 비현금 대변", "NC_CR", None),
            # 장기→유동 대체는 한 계정에서 차변(-), 다른 계정에서 대변(+)으로 나온다.
            # 차변 열이 없으면 장기차입금 쪽이 '그 밖의 변동'으로 떨어진다
            ("유동성 대체 등 비현금 차변", "NC_DR", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None), ("그 밖의 변동", "ADJ", None),
        ]),
        # 1116.36 리스부채는 (1) 이자 반영 증액 (2) 리스료 지급 감액
        # (3) 재평가·리스변경 재측정, 이 셋으로만 움직인다. 그 밖의 변동이 남으면
        # 리스 스케줄을 덜 본 것이다.
        "리스부채": ("K-IFRS 1116.36 리스부채 증감 + 1007.44B", [
            ("신규 리스 인식", "NC_CR", None),
            ("리스부채 이자 (1116.36(1))", "EXP", "이자비용"),
            ("리스료 지급 (1116.36(2))", "FIN_OUT", None),
            # 이자의 지급을 직접법으로 별도 표시하면 리스이자 지급이 DIR 로 온다
            ("리스이자 지급 (직접법)", "DIR", None),
            ("재측정·리스변경 (1116.36(3))", "NC_DR", None),
            ("이자 관련 수익 조정", "REV", None),
            ("환율변동효과", "EXP", "외화환산손실"),
            ("사업결합 승계", "MERGE", None),
            ("영업활동 대체", "WC", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None), ("그 밖의 변동", "ADJ", None),
        ]),
        # 1116.30~35 원가모형. 사용권자산은 감가상각·손상·리스부채 재측정으로 움직인다.
        # 감가상각누계액 행의 변동은 상각이 사실상 전부다.
        "사용권자산": ("K-IFRS 1116.30~35 사용권자산 증감 (1116.53(1) 상각 공시)", [
            ("신규 리스 인식", "NC_DR", None),
            ("사용권자산 상각", "EXP", "사용권자산상각비"),
            ("유휴자산 감가상각", "EXP", "유휴자산감가상각비"),
            ("손상차손", "EXP", "손상차손"),
            ("리스 종료·재측정", "NC_CR", None),
            ("처분손익", "REV", None),
            ("사업결합 승계", "MERGE", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None), ("그 밖의 변동", "ADJ", None),
        ]),
        # 확정급여(DB)는 분개장으로 만들어지지 않는다. 보험수리적 평가보고서
        # (DB보고서)의 순확정급여부채 증감표를 그대로 옮겨 적는 자리다.
        # 1019.120 확정급여원가는 (1) 근무원가 (2) 순확정급여부채의 순이자를
        # 당기손익에, (3) 재측정요소를 기타포괄손익에 인식한다. 1019.57(4) 에 따라
        # 재측정요소는 보험수리적손익과 사외적립자산 수익(순이자 제외분)으로 나뉜다.
        # 여기에 지급액·기여금을 더하면 순확정급여부채 증감이 전부 설명된다.
        # 그 밖의 변동이 남으면 DB보고서의 증감표를 덜 옮긴 것이다.
        "퇴직급여(DB)": ("K-IFRS 1019.120·57(4) 확정급여 조정 [원천: DB보고서]", [
            ("근무원가+순이자 (1019.120(1)(2))", "EXP", "퇴직급여"),
            ("사외적립자산 수익 (1019.130)", "EXP", "퇴직급여(운용자산분)"),
            ("재측정요소 차변 (1019.120(3))", "NC_DR", None),
            ("재측정요소 대변 (1019.120(3))", "NC_CR", None),
            ("지급액·기여금 (영업활동)", "WC", None),
            ("지급액 (직접법)", "DIR", None),
            ("사업결합·정산 (1019.99~112)", "MERGE", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None), ("기타 변동", "ADJ", None),
        ]),
        "충당부채": ("K-IFRS 1037.84 충당부채 조정", [
            ("전입액", "EXP", None), ("환입액", "REV", None),
            ("사용액 (지급)", "WC", None), ("해외사업환산차이 (표시통화 환산)", "FX", None), ("기타 변동", "ADJ", None),
        ]),
        # 1012.58 은 당기손익에, 1012.61A 는 자본·기타포괄손익에 직접 인식하는
        # 법인세효과를 규정한다. 이연법인세 증감은 이 둘로 전부 갈린다.
        # EXP 열에 태그 제약을 걸지 않는다. `법인세비용(이연)` 처럼 회사마다 태그가
        # 달라서, 완전일치를 요구하면 전부 기타 변동으로 떨어진다.
        "이연법인세": ("K-IFRS 1012.58·61A 이연법인세 증감", [
            ("법인세비용 반영 (1012.58)", "EXP", None),
            ("법인세수익 반영", "REV", None),
            ("자본·기타포괄손익 반영 대변 (1012.61A)", "NC_CR", None),
            ("자본·기타포괄손익 반영 차변 (1012.61A)", "NC_DR", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None), ("기타 변동", "ADJ", None),
        ]),
        "자본": ("자본 증감", [
            ("유상증자·자기주식 처분", "FIN_IN", None),
            ("유상감자·자기주식 취득·배당 지급", "FIN_OUT", None),
            ("당기순손익", "NI", None),
            ("비현금 자본거래", "NC_DR", None),
            ("비현금 자본거래 (대변)", "NC_CR", None),
            ("해외사업환산차이 (표시통화 환산)", "FX", None), ("기타 변동", "ADJ", None),
        ]),
    }
    # 그룹별로 어느 자료에서 숫자를 가져오는지. 입력 대장의 근거 열에 그대로 나간다.
    RF_SOURCE = {
        "퇴직급여(DB)": "보험수리적 평가보고서(DB보고서)의 순확정급여부채 증감표. "
                        "분개장으로는 만들어지지 않는다. 확정급여채무 기초·당기근무원가·"
                        "이자원가·보험수리적손익·지급액, 사외적립자산 기초·기여금·"
                        "기대수익·지급액을 그대로 옮긴다",
        "유형자산": "유형자산 명세서 및 감가상각비 계산내역. 취득·처분가액·처분손익·"
                    "상각·대체·차입원가자본화·제각",
        "무형자산": "무형자산 명세서. 취득·처분·상각·정부보조금 대체·손상차손",
        "리스부채": "리스 스케줄(리스 대장). 1116.36 의 세 요소를 그대로 옮긴다 "
                    "— 유효이자, 리스료 지급, 재측정·리스변경. 신규 인식액과 "
                    "유동성 대체도 스케줄에서 나온다. IFRS16 대상 여부 확인 필수",
        "사용권자산": "리스 스케줄의 사용권자산 증감표. 신규 인식·감가상각·손상·"
                      "리스 종료. 유형자산 명세서가 아니라 리스 대장이 원천이다",
        "차입금·사채": "차입금 명세서의 기초·당기증가·당기감소·기말",
        "전환사채": "전환사채 발행조건 및 전환권조정 상각표",
        "종속·관계기업투자": "지분법 평가내역서. 지분법손익·지분법자본변동·배당수취",
        "충당부채": "충당부채 명세서. 전입·환입·사용액",
        "이연법인세": "법인세 계산내역의 이연법인세 증감. 당기손익 반영분과 "
                      "기타포괄손익 반영분을 구분",
    }
    # 예전에는 PLUG_TO_ADJ 로 "이 그룹은 잔여를 기타 변동으로 보낸다"를 관리했다.
    # 이제 잔여를 둘지 말지는 엔진이 계정 단위로 판단한다 (cf_engine.step4).
    # 허용되지 않은 잔여는 어디에도 넣지 않고 미설명으로 남는다.

    RF_DEFAULT = ("계정 증감", [
        ("현금 유출", "INV_OUT", None), ("현금 유입", "INV_IN", None),
        ("비용 가산", "EXP", None), ("수익 차감", "REV", None),
        ("비현금 차변", "NC_DR", None), ("비현금 대변", "NC_CR", None),
        ("영업 자산·부채 변동", "WC", None), ("해외사업환산차이 (표시통화 환산)", "FX", None), ("기타 변동", "ADJ", None),
    ])

    @staticmethod
    def _match_rf_cols(a, cols):
        """계정의 배분 그룹을 총괄표 열에 배정한다. {열 index: 그룹}.

        **그룹이 1차 키, 태그는 보조 키다.** 태그 완전일치를 1차 키로 쓰면
            - 태그가 없는 그룹(당기순이익 NI, 기타 변동 ADJ)은 어느 열에도 못 붙고
            - `법인세비용(이연)` 이 `법인세비용` 열에 안 붙는다
        그래서 전부 '기타 변동' 으로 떨어진다. 회계사가 보는 총괄표에서 당기순이익이
        기타 변동에 들어가 있으면 그 표는 못 쓰는 표다.

        같은 그룹을 받는 열이 여럿이면 (유형자산의 상각 / 손상차손 / 처분손익 모두
        EXP) 태그로 고른다. 태그가 안 맞으면 그 그룹의 남는 열 중 앞선 것에 넣는다.
        """
        have = {g: t for g, t in a.get("slot_tags", {}).items()
                if g in a.get("eng_amt", {})}
        place, taken = {}, set()

        # 1순위. 태그까지 맞는 열
        for i, (lab, g, tg) in enumerate(cols):
            if g in taken or g not in have or tg is None:
                continue
            if norm_account(have[g]) == norm_account(tg):
                place[i] = g
                taken.add(g)

        # 2순위. 그룹만 맞는 열. 태그 제약이 없는 열(tg is None)을 먼저 쓴다.
        for want_free in (True, False):
            for i, (lab, g, tg) in enumerate(cols):
                if i in place or g in taken or g not in have:
                    continue
                if (tg is None) != want_free:
                    continue
                place[i] = g
                taken.add(g)
        return place

    def _rollforward_block(self, ws, r):
        """계정 총괄표. **여기가 입력면이다.**

        명세서에서 취득·처분·상각·비현금을 이 표에 자연스러운 부호(자산이면 취득 +,
        처분·상각 −)로 키인하면, 위 태깅표의 해당 셀이 이 표를 참조해 배분 부호로
        바꿔 받는다. 사람은 총괄표 한 군데만 채운다.
        주 태그(plug)가 걸린 열만 거꾸로 태깅표를 읽어 온다.
        """
        groups = OrderedDict()
        for a in self.accounts:
            if a["is_cash"]:
                continue
            g = self._rf_group(a)
            if g:
                groups.setdefault(g, []).append(a)

        st(ws, r, C_ACC, "계정 총괄표 (Rollforward) — 입력면", bold=True,
           fill=COLOR["info"])
        for c in range(C_CUR, C_ACC + 10):
            st(ws, r, c, None, fill=COLOR["info"])
        r += 1
        st(ws, r, C_ACC, scrub("명세서 raw data 를 여기에 키인한다. 부호는 잔액 증감 "
                               "기준이다 — 자산이면 취득 +, 처분·상각 −, 부채면 차입 +, "
                               "상환 −. 노랑 셀이 입력, 하늘 셀은 산출이다. 위 태깅표가 "
                               "이 표를 참조하므로 태깅표를 직접 고치지 않는다."),
           wrap=True, border=False)
        r += 2

        self.rf_rows = {}
        self.rf_links = []          # (cf_row, group, rf_cell, side)
        for label, rows in groups.items():
            basis, spec = self.RF_SPECS.get(label, self.RF_DEFAULT)
            cols = [(lab, g, tg) for lab, g, tg in spec if g in self.COL]
            ncol = len(cols) + 3          # 기초 + 항목들 + 기말 + 검증
            st(ws, r, C_ACC, "%s   [%s]" % (label, basis), bold=True,
               fill=COLOR["calc"])
            for i in range(1, ncol + 1):
                st(ws, r, C_ACC + i, None, fill=COLOR["calc"])
            r += 1
            header(ws, r, C_ACC, "계정과목")
            header(ws, r, C_ACC + 1, "기초")
            for i, (lab, _, _) in enumerate(cols):
                header(ws, r, C_ACC + 2 + i, lab)
            header(ws, r, C_ACC + 2 + len(cols), "기말")
            header(ws, r, C_ACC + 3 + len(cols), "검증 (0)")
            r += 1
            first = r
            for a in rows:
                cr = a["cf_row"]
                s = "-" if a["side"] == "asset" else ""
                st(ws, r, C_ACC, a["account"])
                st(ws, r, C_ACC + 1, "=%s" % A(C_PRI, cr), num=True)
                # 어느 열에 어느 그룹을 놓을지 먼저 정한다. **그룹이 1차 키다.**
                # 태그 문자열 완전일치로 열을 찾으면 `법인세비용(이연)` 이
                # `법인세비용` 열에 안 붙고, 태그가 없는 그룹(당기순이익·기타 변동)은
                # 아예 어느 열에도 못 들어가 기타 변동으로 떨어진다.
                # 태그는 같은 그룹 열이 여럿일 때 고르는 데만 쓴다.
                place = self._match_rf_cols(a, cols)
                used = set(place.values())
                for i, (lab, g, tg) in enumerate(cols):
                    c = C_ACC + 2 + i
                    if place.get(i) is None:
                        st(ws, r, c, None, fill=COLOR["info"])
                        continue
                    g = place[i]
                    if g == a.get("plug_group"):
                        st(ws, r, c, "=%s(%s)" % (s, self.gref(g, a)),
                           num=True, fill=COLOR["calc"])
                    else:
                        # 엔진이 근거를 갖고 계산한 금액을 입력면에 미리 채운다.
                        # 부호는 잔액 증감 기준이다 (자산이면 취득 +, 처분·상각 −).
                        # 태깅표는 이 셀을 참조하므로 0 으로 두면 엔진 배분이
                        # 지워진다. 회계사는 여기만 고친다.
                        amt = a.get("eng_amt", {}).get(g, 0.0)
                        pre = -amt if a["side"] == "asset" else amt
                        # 워크북 안에서 검증되는 값은 여기서도 참조로 둔다.
                        # 총괄표가 입력면이라 태깅표는 이 셀을 보므로, 여기에
                        # 숫자를 박으면 손익계산서와의 연결이 끊긴다.
                        ref = None
                        if g == "NI" and (a.get("alloc_src", {})
                                          .get("NI") == {"IS"}):
                            ref = self.net_income_ref()
                            if ref and a["side"] == "asset":
                                ref = "=-(" + ref[1:] + ")"
                        st(ws, r, c, ref if ref else pre, num=True,
                           fill=(COLOR["calc"] if ref else COLOR["keyin"]))
                        self.rf_links.append(
                            (cr, g, A(c, r), a["side"],
                             g in (a.get("split_groups") or ())))
                # 그래도 자리가 없는 그룹은 검증이 깨지지 않게 마지막 열로 흡수한다.
                # 여기 들어간 것은 총괄표 열 구성이 그 계정의 거래유형을 못 담고
                # 있다는 뜻이므로 RF_SPECS 를 고쳐야 한다. 그냥 두면 안 된다.
                rest = [g for g in a.get("eng_amt", {}) if g not in used]
                lastc = C_ACC + 1 + len(cols)
                if rest:
                    terms = "+".join(self.gref(g, a) for g in rest)
                    prev = ws.cell(row=r, column=lastc).value
                    add = "%s(%s)" % (s, terms)
                    st(ws, r, lastc,
                       ("%s+%s" % (prev, add)) if isinstance(prev, str)
                       and prev.startswith("=") else "=%s" % add,
                       num=True, fill=COLOR["calc"])
                    self.flag(a["account"], cr, "총괄표 열 부족",
                              "%s 배분이 '%s' 총괄표에 들어갈 열이 없어 마지막 열로 "
                              "흡수됐다. RF_SPECS['%s'] 에 해당 열을 추가한다"
                              % (", ".join(self.amap["columns"][g]["label"]
                                           for g in rest), label, label))
                st(ws, r, C_ACC + 2 + len(cols), "=%s" % A(C_CUR, cr), num=True)
                st(ws, r, C_ACC + 3 + len(cols),
                   "=SUM(%s:%s)-%s" % (A(C_ACC + 1, r), A(C_ACC + 1 + len(cols), r),
                                       A(C_ACC + 2 + len(cols), r)),
                   num=True, fill=COLOR["check"])
                # '기타 변동'(ADJ) 열은 아직 설명되지 않은 증감이다. 0 이 아니면 빨강.
                for i, (lab, g, tg) in enumerate(cols):
                    if g == "ADJ":
                        self._red_if_nonzero(ws, A(C_ACC + 2 + i, r))
                r += 1
            st(ws, r, C_ACC, "%s 소계" % label, bold=True, fill=COLOR["calc"])
            for i in range(1, ncol + 1):
                st(ws, r, C_ACC + i,
                   "=SUM(%s:%s)" % (A(C_ACC + i, first), A(C_ACC + i, r - 1)),
                   num=True, bold=True,
                   fill=(COLOR["check"] if i == ncol else COLOR["calc"]))
            self.rf_rows[label] = (first, r - 1, r)
            if len(cols) and r - 1 >= first:
                self.note_keyin(
                    "총괄표", "%s 증감 입력 범위" % label,
                    "%s:%s" % (A(C_ACC + 2, first), A(C_ACC + 1 + len(cols), r - 1)),
                    self.RF_SOURCE.get(label, "%s. 명세서 raw data 를 잔액 증감 "
                                              "부호로 키인" % basis))
            sub_row, acq_col = r, None
            for i, (lab, g, tg) in enumerate(cols):
                if g in ("INV_OUT",) and ("취득" in lab or "대여" in lab):
                    acq_col = C_ACC + 2 + i
                    break
            r += 1
            if label in ("유형자산", "무형자산", "투자부동산") and acq_col:
                r = self._rf_payable_appendix(ws, r, label, sub_row, acq_col)
            r += 1
        self.row_rf_end = r
        self._link_rollforward(ws)

    def _rf_payable_appendix(self, ws, r, label, sub_row, acq_col):
        """총괄표 옆 미지급금 조정. 발생주의 취득액에서 관련 미지급금 증감을 빼야
        실제 투자활동 현금유출이 된다. 미지급금 증감분은 영업 운전자본이 아니다."""
        st(ws, r, C_ACC, "%s 관련 미지급금 조정 (투자활동 현금유출 산정)" % label,
           bold=True, fill=COLOR["info"])
        for c in range(C_ACC + 1, C_ACC + 5):
            st(ws, r, c, None, fill=COLOR["info"])
        r += 1
        for i, h in enumerate(("구분", "전기말", "당기말", "증감", "비고")):
            header(ws, r, C_ACC + i, h)
        r += 1
        p0 = r
        st(ws, r, C_ACC, "%s 취득 관련 미지급금" % label)
        st(ws, r, C_ACC + 1, 0, num=True, fill=COLOR["keyin"])
        st(ws, r, C_ACC + 2, 0, num=True, fill=COLOR["keyin"])
        st(ws, r, C_ACC + 3, "=%s-%s" % (A(C_ACC + 2, r), A(C_ACC + 1, r)),
           num=True, fill=COLOR["calc"])
        st(ws, r, C_ACC + 4, scrub("미지급금·미지급비용 명세에서 해당 자산 취득 "
                                   "관련분만 뽑아 키인한다"), wrap=True)
        for lab, c in (("전기말", C_ACC + 1), ("당기말", C_ACC + 2)):
            self.note_keyin("미지급금 조정", "%s 취득 관련 미지급금 (%s)"
                            % (label, lab), A(c, r),
                            "미지급금·미지급비용 명세에서 해당 자산 취득 관련분")
        r += 1
        st(ws, r, C_ACC, "%s 처분 관련 미수금" % label)
        st(ws, r, C_ACC + 1, 0, num=True, fill=COLOR["keyin"])
        st(ws, r, C_ACC + 2, 0, num=True, fill=COLOR["keyin"])
        st(ws, r, C_ACC + 3, "=%s-%s" % (A(C_ACC + 2, r), A(C_ACC + 1, r)),
           num=True, fill=COLOR["calc"])
        st(ws, r, C_ACC + 4, scrub("처분대가 중 기말 미수분"), wrap=True)
        p1 = r
        r += 1
        st(ws, r, C_ACC, "발생주의 취득액 (총괄표 소계)", bold=True)
        st(ws, r, C_ACC + 3, "=%s" % A(acq_col, sub_row), num=True,
           fill=COLOR["calc"])
        acc_row = r
        r += 1
        st(ws, r, C_ACC, "현금 취득액 (투자활동 유출)", bold=True,
           fill=COLOR["calc"])
        st(ws, r, C_ACC + 3, "=%s-%s" % (A(C_ACC + 3, acc_row), A(C_ACC + 3, p0)),
           num=True, bold=True, fill=COLOR["calc"])
        st(ws, r, C_ACC + 4, scrub("발생주의 취득액 - 관련 미지급금 증감. "
                                   "미지급금 증감분은 비현금거래로 빼고 영업 "
                                   "운전자본에도 넣지 않는다"), wrap=True)
        r += 1
        st(ws, r, C_ACC, "차이 (0 이어야 함) 현금 취득액 - 공시 투자활동 취득액",
           bold=True, fill=COLOR["check"])
        st(ws, r, C_ACC + 3, 0, num=True, fill=COLOR["check"])
        st(ws, r, C_ACC + 4, scrub("공시 금액을 확정한 뒤 그 셀을 참조해 대사한다"),
           wrap=True)
        return r + 1

    def _link_rollforward(self, ws):
        """태깅표의 키인 슬롯을 총괄표 셀 참조로 바꾼다. 입력면을 하나로 만든다."""
        for cf_row, g, rf_cell, side, split in self.rf_links:
            # 태그가 갈려 행이 늘어난 그룹은 덮지 않는다. 총괄표 셀은 그 계정의
            # 그룹 **총액**이라, 덮으면 첫 행에 전액이 들어가고 갈라 둔 행이
            # 그대로 더해져 계정 검증이 갈라낸 금액만큼 깨진다.
            if split:
                continue
            ac = self.COL[g][1]
            sign = "-" if side == "asset" else ""
            st(ws, cf_row, ac, "=%s%s" % (sign, rf_cell), num=True,
               fill=COLOR["calc"])

    # ------------------------------------------------------------ 리스 (메인 열)
    def _lease_block(self, ws, r):
        st(ws, r, C_ACC, "리스 관련 현금유출 (IFRS16 리스 주석용)", bold=True,
           fill=COLOR["info"])
        for c in range(C_CUR, C_CHK + 1):
            st(ws, r, c, None, fill=COLOR["info"])
        r += 1
        st(ws, r, C_ACC, scrub("전 항목 키인이다. 자동 산출하지 않는다. IFRS16 대상으로 "
                               "본 계약만 리스부채가 잡히고 나머지는 단기·소액 면제로 "
                               "지급임차료 등에 묻혀 있다. 그 구분은 리스 대장을 본 "
                               "사람만 안다."), wrap=True, border=False)
        r += 1
        for c, v in ((C_ACC, "구분"), (C_CUR, "당기"), (C_PRI, "전기"),
                     (C_DIF, "참고치"), (C_CHK, "근거")):
            header(ws, r, c, v)
        r += 1
        first = r

        lease_tag = next((t for t in self.tags["FIN_OUT"] if "리스료" in t), None)
        ref1 = ("=%s" % A(C_CUR, self.detail_rows[lease_tag][0])) \
            if (lease_tag and lease_tag in self.detail_rows) else 0
        dir_amt = self.COL["DIR"][1]
        terms = "+".join(A(dir_amt, rr) for _, rr, _ in self.lease_rows)
        ref2 = ("=-(%s)" % terms) if (terms and self.direct_on) else 0
        accs = ", ".join(x for x, _, _ in self.lease_rows) or "없음"
        refs = [
            (ref1, "재무활동 세부 '%s' 행" % (lease_tag or "리스료의 지급")),
            (ref2, "직접법 이자의 지급 태그 중 리스 계정 행 합계"),
            (0, "참고치 없음. 리스 대장에서 12개월 이하 리스 확인"),
            (0, "참고치 없음. 리스 대장에서 소액자산 리스 확인"),
        ]
        # 1) 리스료의 지급은 이미 배분에서 확정돼 있다. 0 으로 비워 두면 아래
        # 차이 행이 그 금액만큼 뜬 채로 산출물이 나간다. 도출값을 채워 두고
        # 리스 대장으로 확정하게 한다. 단기·소액 리스료는 대장을 봐야 안다.
        lease_paid = 0.0
        if self.engine is not None and lease_tag:
            lease_paid = sum(a for t2, a in self.engine.lines("FIN_OUT")
                             if t2 == lease_tag)
        for i, (item, (ref, basis)) in enumerate(
                zip(self.amap["lease_block"], refs)):
            st(ws, r, C_ACC, item)
            pre = lease_paid if (i == 0 and abs(lease_paid) > 0.5) else 0
            if i == 0 and pre:
                basis = ("배분에서 도출된 리스료의 지급 (1116.36 항등식). "
                         "리스 대장으로 확정한다. " + basis)
            st(ws, r, C_CUR, pre, num=True, fill=COLOR["keyin"])
            st(ws, r, C_PRI, 0, num=True, fill=COLOR["keyin"])
            st(ws, r, C_DIF, ref, num=True, fill=COLOR["info"])
            st(ws, r, C_CHK, scrub(basis), wrap=True)
            self.note_keyin("리스", item, A(C_CUR, r), basis)
            r += 1
        st(ws, r, C_ACC, "리스의 총 현금유출", bold=True, fill=COLOR["calc"])
        for c in (C_CUR, C_PRI):
            st(ws, r, c, "=SUM(%s:%s)" % (A(c, first), A(c, r - 1)),
               num=True, bold=True, fill=COLOR["calc"])
        st(ws, r, C_CHK, scrub("리스 주석에 그대로 들어간다"), wrap=True)
        self.lease_total_row = r
        r += 1
        st(ws, r, C_ACC, "차이 (0 이어야 함) 리스료의 지급 - 재무활동 리스 태그",
           bold=True, fill=COLOR["check"])
        st(ws, r, C_CUR, "=%s-%s" % (A(C_CUR, first), A(C_DIF, first)),
           num=True, bold=True, fill=COLOR["check"])
        st(ws, r, C_CHK, scrub("리스 대장 기준 지급액과 태그 배분액이 다르면 "
                               "태그 배분을 고친다"), wrap=True)
        self.row_lease_end = r

    # ------------------------------------------------------------ 컨버전 (메인 열)
    def _conversion_block(self, ws, r):
        st(ws, r, C_ACC, "컨버전 회계처리 확인", bold=True, fill=COLOR["info"])
        for c in range(C_CUR, C_CHK + 1):
            st(ws, r, c, None, fill=COLOR["info"])
        r += 1
        st(ws, r, C_ACC, scrub("리스와 확정급여(DB)는 회사 장부(ERP)에 없고 정산표 "
                               "컨버전 회계처리로만 반영되는 경우가 흔하다. 분개장을 "
                               "뒤져도 안 나온다. 정산표 수정분개와 수정사항 시트를 "
                               "직접 확인한다."), wrap=True, border=False)
        r += 1
        for c, v in ((C_ACC, "계정과목"), (C_CUR, "수정분개 순액 (Dr-Cr)"),
                     (C_PRI, "구분"), (C_DIF, "CF검증 행"), (C_CHK, "확인 내용")):
            header(ws, r, c, v)
        r += 1

        seen = set()
        rows = []
        for acc, cf_row, conv in self.lease_rows:
            rows.append((acc, cf_row, conv, "리스"))
            seen.add(acc)
        for acc, cf_row, conv in self.db_rows:
            if acc not in seen:
                rows.append((acc, cf_row, conv, "확정급여(DB)"))
                seen.add(acc)
        for a in self.accounts:
            if a["account"] in seen or abs(a["conv"]) <= 0.5:
                continue
            rows.append((a["account"], a.get("cf_row"), a["conv"], "기타"))

        if not rows:
            st(ws, r, C_ACC, "리스·확정급여 계정과 수정분개가 걸린 계정이 없다",
               wrap=True)
            r += 1
        for acc, cf_row, conv, kind in rows:
            has = abs(conv) > 0.5
            st(ws, r, C_ACC, acc)
            st(ws, r, C_CUR, conv, num=True)
            st(ws, r, C_PRI, kind, align="center",
               fill=(COLOR["review"] if kind != "기타" else None))
            st(ws, r, C_DIF, cf_row if cf_row else "", align="center")
            if kind == "리스":
                note = ("수정분개 있음. 수정사항 시트 Ref 확인. 리스 원금·이자 배분 근거"
                        if has else
                        "수정분개 없음. 회사 장부에 직접 반영됐는지, 또는 승계·신규 인식인지 확인")
            elif kind == "확정급여(DB)":
                note = ("수정분개 있음. 수정사항 시트 Ref 확인. 근무원가·이자원가·"
                        "보험수리적손익·지급액 구분" if has else
                        "수정분개 없음. 회사 장부에 직접 반영됐는지 확인")
            else:
                note = "수정분개 있음. 현금흐름이 아니면 조정분개 열로 뺀다"
            st(ws, r, C_CHK, scrub(note), wrap=True,
               fill=(COLOR["review"] if (kind != "기타" and not has) else None))
            r += 1
        self.row_conv_end = r

    @staticmethod
    def _direct_basis(item):
        """직접법 항목별 근거 자료 안내. 어디서 숫자를 가져와야 하는지 적어준다."""
        t = item
        if "(당기 발생)" in t:
            return "손익계산서. Raw_원장 항목별 집계와 교차확인"
        if "미수수익" in t:
            return "재무상태표 미수수익 잔액 중 이자 관련분. 계정별잔액명세서"
        if "미지급이자" in t:
            return "미지급비용 중 이자 관련분. 계정별잔액명세서"
        if "선급이자" in t or "선수이자" in t:
            return "선급비용·선수수익 중 이자 관련분"
        if "미수배당금" in t or "선수배당금" in t:
            return "미수금·선수금 중 배당 관련분"
        if "지급수수료 차감" in t:
            return "배당 수취 시 원천징수·수수료가 있으면 차감"
        if "선납세금" in t or "미지급법인세" in t:
            return "재무상태표 해당 계정 잔액. 기초·기말 각각"
        if "이연법인세" in t:
            return "이연법인세 계산내역. 기초·기말 각각. 현금 유출입 없음"
        if "자본·기타포괄손익 직접반영" in t:
            return "자본·OCI 에 직접 반영된 법인세효과. 손익 밖으로 나간 부분"
        if "추납액" in t:
            return "법인세 추납·환급 중 잡손실·잡이익으로 처리된 금액"
        if "현재가치할인차금" in t or "현할차" in t:
            return "유효이자율 상각액. 현금 수취가 아니므로 이자수취에서 차감"
        if "차입원가자본화" in t:
            return "자본화된 차입원가. 투자활동으로 대체하되 지급이자는 총액 공시(1007.32)"
        if "리스부채 유효이자" in t:
            return "리스 스케줄의 유효이자. 리스 블록 2) 항목과 일치해야 한다"
        if "전환권조정" in t or "사채할인발행차금" in t:
            return "상각액. 현금 지급이 아니므로 이자지급에서 차감"
        return "계정별잔액명세서·원장에서 확인"

    # 직접법 기초·기말 항목 -> 재무상태표 계정. 계정별잔액명세서를 손으로 뒤지지
    # 않도록 정산표 BS 잔액을 직접 물어온다. 부호는 현금흐름 산출식 기준이다.
    _DIRECT_BS = {
        "미수수익 (기초)": ("미수수익", "pri", 1),
        "미수수익 (기말)": ("미수수익", "cur", -1),
        "선수이자 (기초)": ("선수수익", "pri", -1),
        "선수이자 (기말)": ("선수수익", "cur", 1),
        "미지급이자 (기초)": ("미지급비용", "pri", -1),
        "미지급이자 (기말)": ("미지급비용", "cur", 1),
        "선급이자 (기초)": ("선급비용", "pri", 1),
        "선급이자 (기말)": ("선급비용", "cur", -1),
        "선납세금 (기초)": ("선급법인세", "pri", 1),
        "선납세금 (기말)": ("선급법인세", "cur", -1),
        "미지급법인세 (기초)": ("미지급법인세", "pri", -1),
        "미지급법인세 (기말)": ("미지급법인세", "cur", 1),
        "이연법인세자산 (기초)": ("이연법인세자산", "pri", 1),
        "이연법인세자산 (기말)": ("이연법인세자산", "cur", -1),
        "이연법인세부채 (기초)": ("이연법인세부채", "pri", -1),
        "이연법인세부채 (기말)": ("이연법인세부채", "cur", 1),
    }
    _DIRECT_BS_ALT = {
        "선급법인세": ("선납세금", "당기법인세자산"),
        "미지급법인세": ("당기법인세부채",),
    }
    # 계정 전액을 물어오면 틀리는 항목. 그 계정 안에서 해당 성격분만 떼어내야 한다.
    #   미수배당금은 미수금의 일부다. 미수금 전액(9억)을 미수배당금으로 쓰면
    #   배당금 수취 현금흐름이 통째로 깨진다. 계정별잔액명세서를 봐야 안다.
    # 정산표 잔액으로는 알 수 없으므로 참조를 만들지 않고 근거를 요구한다.
    _DIRECT_SUBLEDGER = {
        "미수배당금 (기초)": ("미수금", "전기말"),
        "미수배당금 (기말)": ("미수금", "당기말"),
        "선수배당금 (기초)": ("선수금", "전기말"),
        "선수배당금 (기말)": ("선수금", "당기말"),
        # 미지급비용에는 미지급이자 말고 미지급 퇴직금·급여·수수료가 다 섞인다.
        # 전액을 미지급이자로 쓰면 이자지급 현금흐름이 수억 단위로 틀린다.
        "미지급이자 (기초)": ("미지급비용", "전기말"),
        "미지급이자 (기말)": ("미지급비용", "당기말"),
        "선급이자 (기초)": ("선급비용", "전기말"),
        "선급이자 (기말)": ("선급비용", "당기말"),
        "선수이자 (기초)": ("선수수익", "전기말"),
        "선수이자 (기말)": ("선수수익", "당기말"),
    }

    # 직접법 '당기 발생' 행 -> 손익계산서 계정명. 숫자를 박지 않고 IS 를 참조한다.
    _DIRECT_PL = {
        "이자수익 (당기 발생)": ("이자수익", 1),
        "배당금수익 (당기 발생)": ("배당금수익", 1),
        "이자비용 (당기 발생)": ("이자비용", -1),
        "법인세비용 (당기 발생)": ("법인세비용", -1),
    }

    def _direct_pl_ref(self, item):
        """직접법 '당기 발생' 행을 손익계산서에 연결한다. 0 키인으로 두지 않는다."""
        hit = self._DIRECT_PL.get(item)
        if not hit:
            return None
        name, sign = hit
        ref = self.pl_ref(name)
        if not ref:
            return None
        if sign < 0:
            ref = "=-(" + ref[1:] + ")"
        note = ("손익계산서·제조원가의 '%s' 계정 합계를 참조한다. 이 계정에 이자·배당 "
                "이외 성격이 섞여 있으면 이 셀을 직접 고친다" % name)
        return ref, note

    def _direct_cf_ref(self, item):
        """CF검증 태깅표 안에서 이미 확정된 값을 직접법 산출에 연결한다.

        자본·기타포괄손익에 직접 인식한 법인세효과(1012.61A)는 이연법인세 계정의
        비현금 열에 이미 배분돼 있다. 그걸 0 키인으로 다시 두면 법인세 납부액이
        그만큼 어긋난다. 법인세 납부액 차이가 나면 이것부터 의심한다.
        """
        if "자본·기타포괄손익 직접반영" not in item:
            return None
        cells = []
        for a in self.accounts:
            if self._rf_group(a) != "이연법인세" or not a.get("cf_row"):
                continue
            for g in ("NC_DR", "NC_CR"):
                if g in a.get("eng_amt", {}):
                    cells.append(self.gref(g, a))
        if not cells:
            return None
        return ("=-(%s)" % "+".join(cells),
                "이연법인세 계정의 비현금 열 합계. 자본·기타포괄손익에 직접 인식한 "
                "법인세효과(1012.61A)는 손익 밖으로 나갔으므로 납부액 산정에서 뺀다")

    def _direct_bs_ref(self, item):
        """직접법 기초·기말 항목을 정산표 BS 행에 연결한다."""
        sub = self._DIRECT_SUBLEDGER.get(item)
        if sub:
            # 참조를 만들지 않는다. 계정 전액을 물어오면 틀린다.
            return None
        hit = self._DIRECT_BS.get(item)
        if not hit:
            return None
        name, which, sign = hit
        # 같은 성격을 회사마다 다른 이름으로 쓴다 (선급법인세 = 선납세금 = 당기법인세자산).
        # 이름마다 가장 짧게 맞는 계정 하나씩 고르고, 둘 이상 있으면 더한다
        picks = []
        for nm in [name] + list(self._DIRECT_BS_ALT.get(name, ())):
            target = norm_account(nm)
            best = None
            for a in self.accounts:
                acc = norm_account(a["account"])
                if target in acc and (best is None
                                      or len(acc) < len(norm_account(best["account"]))):
                    best = a
            if best is not None and best not in picks:
                picks.append(best)
        if not picks:
            return None
        spec = self.cmap["wtb_bs"]
        col = CL(spec["col_pri"] if which == "pri" else spec["col_cur"])
        refs = "+".join("%s!%s%d" % (SR(spec["sheet"]), col, b["wtb_row"]) for b in picks)
        ref = ("-(%s)" % refs) if sign < 0 else refs
        note = ("정산표 %s (%s). 계정 '%s' 전액을 물어온다. 이자·배당 관련분만 "
                "떼어내야 하면 이 셀을 직접 고친다"
                % (", ".join("%s!%s%d" % (spec["sheet"], col, b["wtb_row"]) for b in picks),
                   "전기말" if which == "pri" else "당기말", ", ".join(b["account"] for b in picks)))
        return "=" + ref, note

    # ------------------------------------------------------------ 직접법 (메인 열)
    def _direct_block(self, ws, r):
        if not self.direct_on:
            st(ws, r, C_ACC, scrub("일반기업회계기준 적용. 전부 간접법이므로 직접법 "
                                   "현금흐름 산출 블록을 만들지 않는다."), wrap=True,
               border=False)
            self.row_direct_end = r + 1
            return
        st(ws, r, C_ACC, "직접법 현금흐름 산출", bold=True, fill=COLOR["info"])
        for c in range(C_CUR, C_CHK + 1):
            st(ws, r, c, None, fill=COLOR["info"])
        r += 1
        for title, items, target in (
            ("이자수취 현금흐름",
             ["이자수익 (당기 발생)", "미수수익 (기초)", "미수수익 (기말)",
              "선수이자 (기초)", "선수이자 (기말)",
              "보증금 현재가치할인차금 상각", "장기미수금 현할차 상각"],
             "이자의 수취"),
            ("배당금수취 현금흐름",
             ["배당금수익 (당기 발생)", "미수배당금 (기초)", "미수배당금 (기말)",
              "선수배당금 (기초)", "선수배당금 (기말)", "지급수수료 차감"],
             "배당금의 수취"),
            ("이자지급 현금흐름",
             ["이자비용 (당기 발생)", "미지급이자 (기초)", "미지급이자 (기말)",
              "선급이자 (기초)", "선급이자 (기말)",
              "리스부채 유효이자", "전환사채 전환권조정 상각",
              "사채할인발행차금 상각", "차입원가자본화"],
             "이자의 지급"),
            ("법인세납부 현금흐름",
             ["법인세비용 (당기 발생)", "선납세금 (기초)", "선납세금 (기말)",
              "미지급법인세 (기초)", "미지급법인세 (기말)",
              "이연법인세자산 (기초)", "이연법인세자산 (기말)",
              "이연법인세부채 (기초)", "이연법인세부채 (기말)",
              "자본·기타포괄손익 직접반영", "법인세 추납액 (잡손실)"],
             "법인세의 납부")):
            if target not in self.sum_rows:
                continue          # 정책상 직접법 줄이 아니다 (제1118호: 이자·배당은 투자·재무)
            st(ws, r, C_ACC, title, bold=True)
            r += 1
            first = r
            # 배분 파일이 이 항목의 산출 내역을 줬으면 그것을 그대로 쓴다.
            # 검증기(cf_verify.py)가 대사한 바로 그 숫자여야 두 산출물이 안 갈린다.
            chk = self.direct_checks.get(target)
            if chk and chk.get("build_up"):
                for b in chk["build_up"]:
                    st(ws, r, C_ACC, str(b.get("item", "")), indent=1)
                    st(ws, r, C_CUR, float(b.get("amount", 0)), num=True,
                       fill=COLOR["keyin"])
                    st(ws, r, C_CHK, scrub(chk.get("basis", "")), wrap=True,
                       border=False)
                    self.note_keyin("직접법 %s" % title.replace(" 현금흐름", ""),
                                    str(b.get("item", "")), A(C_CUR, r),
                                    chk.get("basis", ""))
                    r += 1
                items = []
            for it in items:
                st(ws, r, C_ACC, it, indent=1)
                # 워크북 안에서 검증되는 것은 참조로 연결한다. 손익계산서에 있는
                # '당기 발생' 을 0 키인으로 두면 직접법 검증이 영원히 0 이 안 된다.
                ref = (self._direct_pl_ref(it) or self._direct_cf_ref(it)
                       or self._direct_bs_ref(it))
                if ref:
                    st(ws, r, C_CUR, ref[0], num=True, fill=COLOR["calc"])
                    st(ws, r, C_CHK, scrub(ref[1]), wrap=True, border=False)
                else:
                    sub = self._DIRECT_SUBLEDGER.get(it)
                    st(ws, r, C_CUR, 0, num=True,
                       fill=(COLOR["review"] if sub else COLOR["keyin"]))
                    basis = self._direct_basis(it)
                    if sub:
                        basis = ("'%s' 계정 안의 %s 분만 떼어낸다. 계정별잔액명세서 "
                                 "%s 잔액을 확인해 키인한다. 정산표에는 %s 전액만 "
                                 "있으므로 그 값을 그대로 쓰면 틀린다"
                                 % (sub[0], it.split(" (")[0], sub[1], sub[0]))
                        self.flag(sub[0], r, "계정별잔액명세서 필요",
                                  "직접법 %s: %s" % (it, basis))
                    self.note_keyin("직접법 %s" % title.replace(" 현금흐름", ""),
                                    it, A(C_CUR, r), basis)
                r += 1
            st(ws, r, C_ACC, "합계", bold=True, fill=COLOR["calc"])
            st(ws, r, C_CUR, "=SUM(%s:%s)" % (A(C_CUR, first), A(C_CUR, r - 1)),
               num=True, bold=True, fill=COLOR["calc"])
            r += 1
            st(ws, r, C_ACC, "차이 (0 이어야 함) 산출액 - 태그 합계", bold=True,
               fill=COLOR["check"])
            st(ws, r, C_CUR, "=%s-%s"
               % (A(C_CUR, r - 1), A(C_CUR, self.sum_rows[target])),
               num=True, bold=True, fill=COLOR["check"])
            r += 2
        self.row_direct_end = r

    # ------------------------------------------------------------ 입력 대장
    def _keyin_register(self, ws, r):
        """키인해야 하는 자리를 한 표에 모은다. 여기를 다 채우면 검증이 끝난다."""
        st(ws, r, C_ACC, "입력 대장 (여기를 채우면 검증이 완결된다)", bold=True,
           fill=COLOR["info"])
        for c in range(C_CUR, C_ACC + 6):
            st(ws, r, c, None, fill=COLOR["info"])
        r += 1
        st(ws, r, C_ACC, scrub("노랑 셀은 사람이 넣어야 하는 자리다. 아래 목록을 "
                               "위에서부터 채우고 상태가 전부 '입력' 이 되면 "
                               "검증행이 0 으로 떨어진다. 총괄표는 범위로 묶어 "
                               "표시했다."), wrap=True, border=False)
        r += 1
        for i, h in enumerate(("구분", "항목", "위치", "현재값", "상태", "근거 자료")):
            header(ws, r, C_ACC + i, h)
        r += 1
        order = {"총괄표": 0, "미지급금 조정": 1, "리스": 2}
        rows = sorted(self.keyin_log,
                      key=lambda x: (order.get(x["kind"], 3), x["kind"]))
        for x in rows:
            st(ws, r, C_ACC, x["kind"])
            st(ws, r, C_ACC + 1, x["item"], wrap=True)
            st(ws, r, C_ACC + 2, x["cell"], align="center")
            if ":" in x["cell"]:
                st(ws, r, C_ACC + 3, "=COUNTIF(%s,0)" % x["cell"], num=True)
                st(ws, r, C_ACC + 4, '=IF(%s=0,"입력","미입력 "&%s&"칸")'
                   % (A(C_ACC + 3, r), A(C_ACC + 3, r)), align="center",
                   fill=COLOR["check"])
            else:
                st(ws, r, C_ACC + 3, "=%s" % x["cell"], num=True)
                st(ws, r, C_ACC + 4, '=IF(%s=0,"미입력","입력")' % A(C_ACC + 3, r),
                   align="center", fill=COLOR["check"])
            st(ws, r, C_ACC + 5, scrub(x["basis"]), wrap=True)
            r += 1
        st(ws, r, C_ACC, "미입력 건수", bold=True, fill=COLOR["check"])
        st(ws, r, C_ACC + 4,
           '=COUNTIF(%s:%s,"미입력*")' % (A(C_ACC + 4, r - len(rows)),
                                          A(C_ACC + 4, r - 1)),
           num=True, bold=True, fill=COLOR["check"])
        st(ws, r, C_ACC + 5, scrub("0 이 되어야 현금흐름표가 완결된다"), wrap=True)
        self.row_keyin_end = r + 1
        return r + 1

    # ------------------------------------------------------------ 보조 (우측)
    def _side_blocks(self, ws):
        t = self.row_total
        c0 = SIDE_COL
        r = ROW_GROUP

        st(ws, r, c0, "태그 역검증 (오타 탐지)", bold=True, fill=COLOR["info"])
        r += 1
        header(ws, r, c0, "구분")
        header(ws, r, c0 + 1, "합계")
        r += 1
        for g, label in (("EXP", "비용가산"), ("REV", "수익차감"),
                         ("WC", "자산부채변동")):
            tc, ac = self.COL[g]
            st(ws, r, c0, "%s 사전 태그 합계" % label)
            terms = "+".join(
                'SUMIF($%s$%d:$%s$%d,"%s",$%s$%d:$%s$%d)'
                % (CL(tc), ROW_FIRST, CL(tc), t - 1, tag,
                   CL(ac), ROW_FIRST, CL(ac), t - 1)
                for tag in self.tags[g]) or "0"
            st(ws, r, c0 + 1, "=%s" % terms, num=True)
            r += 1
            st(ws, r, c0, "차이 (0 이어야 함) 사전 태그 합계 - 열 합계", bold=True,
               fill=COLOR["check"])
            st(ws, r, c0 + 1, "=%s-%s" % (A(c0 + 1, r - 1), A(ac, t)),
               num=True, bold=True, fill=COLOR["check"])
            r += 2

        r += 2
        st(ws, r, c0, "확인 목록 (배분 전 반드시 훑는다)", bold=True, fill=COLOR["info"])
        r += 1
        if self.flags:
            header(ws, r, c0, "계정과목")
            header(ws, r, c0 + 1, "CF검증 행")
            header(ws, r, c0 + 2, "구분")
            header(ws, r, c0 + 3, "확인 내용")
            r += 1
            order = {"규칙 없음": 0, "당좌차월": 1, "총액 표시": 2, "성격 확인": 3}
            for f in sorted(self.flags,
                            key=lambda x: (order.get(x["kind"], 9), x["row"])):
                st(ws, r, c0, f["account"])
                st(ws, r, c0 + 1, f["row"], align="center")
                st(ws, r, c0 + 2, f["kind"],
                   fill=(COLOR["review"] if f["kind"] == "규칙 없음"
                         else COLOR["warning"]))
                st(ws, r, c0 + 3, scrub(f["note"]), wrap=True)
                r += 1
        else:
            st(ws, r, c0, "확인 항목 없음")

        for i, w in enumerate((46, 20, 20, 60)):
            ws.column_dimensions[CL(c0 + i)].width = w

    # ------------------------------------------------------------ 공시용(CF)
    def build_disclosure(self):
        name = self.SN["disclosure"]
        ws = self.fresh_sheet(name)
        chk = SR(self.SN["check"])
        me = SR(name)

        st(ws, 1, 2, "현금흐름표", bold=True, border=False)
        st(ws, 2, 2, self.meta.get("entity", ""), border=False)
        st(ws, 3, 2, "(단위 : 원)", border=False)
        st(ws, 1, 8, self.meta.get("cur_period_label", ""), border=False)
        st(ws, 2, 8, self.meta.get("pri_period_label", ""), border=False)

        r = 4
        for c, v in ((2, "과                        목"), (3, "당기"), (4, "전기"),
                     (5, "검증"), (6, "전기보고서 대사")):
            header(ws, r, c, v)
        header(ws, r, 8, "과   목")
        header(ws, r, 9, "주 석")
        header(ws, r, 10, "전기 공시금액")
        r += 1

        def line(label, formula, *, bold=False, fill=None, verify=None):
            nonlocal r
            st(ws, r, 2, label, bold=bold, fill=fill)
            st(ws, r, 3, formula, num=True, bold=bold, fill=fill)
            st(ws, r, 4, 0, num=True, fill=COLOR["keyin"])
            if verify:
                st(ws, r, 5, verify, fill=COLOR["check"], align="center")
            st(ws, r, 6, "=D%d=J%d" % (r, r), fill=COLOR["check"], align="center")
            r += 1
            return r - 1

        S = self.sum_rows
        op_head = r
        line("영업활동현금흐름", None, bold=True, fill=COLOR["calc"],
             verify="=C%d=%s!%s" % (r, chk, A(C_CUR, self.row_op)))
        line("당기순이익(손실)", "=%s!%s" % (chk, A(C_CUR, S["당기순이익"])))
        if self.gaap == "kgaap":
            # 일반기업회계기준 제2장 문단 2.65 의 세 구분을 그대로 쓴다
            line("현금의 유출이 없는 비용 등의 가산", "=%s!%s" % (chk, A(C_CUR, S["비용가산"])))
            line("현금의 유입이 없는 수익 등의 차감", "=%s!%s" % (chk, A(C_CUR, S["수익차감"])))
            line("영업활동으로 인한 자산·부채의 변동", "=%s!%s" % (chk, A(C_CUR, S["자산부채변동"])))
        else:
            line("당기순이익조정을 위한 가감",
                 "=%s!%s+%s!%s" % (chk, A(C_CUR, S["비용가산"]),
                                   chk, A(C_CUR, S["수익차감"])))
            line(WC_LINE, "=%s!%s" % (chk, A(C_CUR, S["자산부채변동"])))
        if self.direct_on:
            labels = {"이자의 수취": "이자수취(영업)", "이자의 지급": "이자지급(영업)",
                      "배당금의 수취": "배당의 수취", "법인세의 납부": "법인세납부(환급)"}
            for d in self.policy["direct_lines"]:
                if d in S:
                    line(labels.get(d, d), "=%s!%s" % (chk, A(C_CUR, S[d])))
            for x in getattr(self, "orphan_dir", []):
                if x in S:
                    line(x, "=%s!%s" % (chk, A(C_CUR, S[x])))
        ws.cell(row=op_head, column=3).value = "=SUM(C%d:C%d)" % (op_head + 1, r - 1)

        act_heads = {}
        for title, groups, srow in (
                ("투자활동현금흐름", ("INV_IN", "INV_OUT"), self.row_inv),
                ("재무활동현금흐름", ("FIN_IN", "FIN_OUT"), self.row_fin)):
            head = r
            act_heads[title] = head
            line(title, None, bold=True, fill=COLOR["calc"],
                 verify="=C%d=%s!%s" % (r, chk, A(C_CUR, srow)))
            for g in groups:
                tc, ac = self.COL[g]
                for tag in self.ordered_tags(g):
                    st(ws, r, 2, tag)
                    st(ws, r, 3, "=SUMIFS(%s!$%s$%d:$%s$%d,%s!$%s$%d:$%s$%d,%s!$B%d)"
                       % (chk, CL(ac), ROW_FIRST, CL(ac), self.row_total - 1,
                          chk, CL(tc), ROW_FIRST, CL(tc), self.row_total - 1,
                          me, r), num=True)
                    st(ws, r, 4, 0, num=True, fill=COLOR["keyin"])
                    st(ws, r, 6, "=D%d=J%d" % (r, r), fill=COLOR["check"],
                       align="center")
                    r += 1
            ws.cell(row=head, column=3).value = "=SUM(C%d:C%d)" % (head + 1, r - 1)

        fx = line("현금및현금성자산에 대한 환율변동효과",
                  "=%s!%s" % (chk, A(C_CUR, self.row_fx)))
        inc = line("현금및현금성자산의순증가(감소)",
                   "=C%d+C%d+C%d+C%d" % (op_head, act_heads["투자활동현금흐름"],
                                         act_heads["재무활동현금흐름"], fx), bold=True)
        beg = line("기초현금및현금성자산",
                   "=%s!%s" % (chk, A(C_CUR, S["기초 현금및현금성자산"])))
        end = line("기말현금및현금성자산", "=SUM(C%d:C%d)" % (inc, beg), bold=True,
                   fill=COLOR["calc"])
        r += 1
        st(ws, r, 2, "차이 (0 이어야 함) 기말현금및현금성자산 - CF검증 기말현금",
           bold=True, fill=COLOR["check"])
        st(ws, r, 3, "=C%d-%s!%s" % (end, chk, A(C_CUR, self.row_end_cash)),
           num=True, bold=True, fill=COLOR["check"])

        ws.sheet_view.showGridLines = False
        for i, w in ((1, 3), (2, 44), (3, 20), (4, 20), (5, 12), (6, 16),
                     (7, 3), (8, 40), (9, 8), (10, 20)):
            ws.column_dimensions[CL(i)].width = w
        ws.freeze_panes = "C5"
        return ws

    # ------------------------------------------------------------ CF주석 검토
    def build_notes(self):
        ws = self.fresh_sheet(self.SN["notes"])
        chk = SR(self.SN["check"])
        nb0, nb1 = self.note_block

        st(ws, 2, 1, "현금흐름표(CF) 주석 검토", bold=True, border=False)
        st(ws, 4, 1, "현금흐름표", bold=True, border=False)

        # (1) 영업으로부터 창출된 현금
        r = 6
        st(ws, r, 1, "(1) 당기 및 전기의 영업으로부터 창출된 현금은 다음과 같습니다.",
           bold=True, border=False)
        r += 1
        st(ws, r, 3, "(단위: 천원)", border=False)
        r += 1
        for c, v in ((1, "영업창출현금흐름 항목"), (2, "당기"), (3, "전기")):
            header(ws, r, c, v)
        r += 1
        for row in range(nb0, nb1 + 1):
            label = self.ws_check.cell(row=row, column=C_ACC).value
            if not label:
                continue
            bold = str(label)[:2] in ("1.", "2.", "3.", "4.") or label == "영업창출현금흐름"
            st(ws, r, 1, label, bold=bold)
            st(ws, r, 2, "=ROUND(%s!%s/1000,0)" % (chk, A(C_CUR, row)),
               num=True, bold=bold)
            st(ws, r, 3, 0, num=True, fill=COLOR["keyin"])
            r += 1

        # (2) 현금 유입·유출이 없는 중요한 거래
        r += 2
        st(ws, r, 1, "(2) 당기 및 전기의 투자와 재무활동 중 현금의 유입과 유출이 없는 "
                     "중요한 거래내역은 다음과 같습니다.", bold=True, border=False)
        r += 1
        st(ws, r, 1, "(단위 : 천원)", border=False)
        r += 1
        for c, v in ((1, "구 분"), (2, "당 기"), (3, "전 기")):
            header(ws, r, c, v)
        r += 1
        nc = []
        for g in ("NC_DR", "NC_CR"):
            for tag in self.ordered_tags(g):
                nc.append((tag, g))
        for tag, g in nc:
            tc, ac = self.COL[g]
            st(ws, r, 1, tag)
            st(ws, r, 2, "=ROUND(SUMIFS(%s!$%s$%d:$%s$%d,%s!$%s$%d:$%s$%d,A%d)/1000,0)"
               % (chk, CL(ac), ROW_FIRST, CL(ac), self.row_total - 1,
                  chk, CL(tc), ROW_FIRST, CL(tc), self.row_total - 1, r), num=True)
            st(ws, r, 3, 0, num=True, fill=COLOR["keyin"])
            r += 1
        st(ws, r, 1, scrub("유의성 판단은 회계사가 한다. 유동성 대체, 계정 재분류, "
                           "리스 인식, 전환, 무상증자, 현물출자, 연불구입 중 유의적인 "
                           "것만 주석에 올린다"), wrap=True, border=False)

        # (3) 재무활동에서 생기는 부채의 주요변동
        r += 3
        st(ws, r, 1, "(3) 보고기간 중 재무활동에서 생기는 부채의 주요변동 사항은 "
                     "다음과 같습니다.", bold=True, border=False)
        r += 1
        st(ws, r, 1, "(단위 : 천원)", border=False)
        r += 1
        cols = ["구분", "기초"]
        if self.has_merger:
            cols.append("사업결합으로 인한 취득")
        cols += ["재무활동 현금흐름", "이자비용", "기타 (비현금·비재무)",
                 "미설명 차이", "기말", "검증 (0)"]
        for i, v in enumerate(cols):
            header(ws, r, 1 + i, v)
        r += 1
        first = r
        spec = self.cmap["wtb_bs"]
        sh = SR(spec["sheet"])
        cur_col, pri_col = CL(spec["col_cur"]), CL(spec["col_pri"])
        fin_accounts = [a for a in self.accounts
                        if a["side"] == "liability"
                        and (a["rule"] or {}).get("primary", {})
                                              .get("g", "").startswith("FIN")]
        for a in fin_accounts:
            cr = a["cf_row"]
            c = 1
            st(ws, r, c, a["account"]); c += 1
            st(ws, r, c, "=ROUND(%s!%s%d/1000,0)" % (sh, pri_col, a["wtb_row"]),
               num=True); c += 1
            if self.has_merger:
                st(ws, r, c, "=ROUND(-%s!%s/1000,0)"
                   % (chk, self.gref("MERGE", a)), num=True); c += 1
            st(ws, r, c, "=ROUND((%s!%s+%s!%s)/1000,0)"
               % (chk, self.gref("FIN_OUT", a),
                  chk, self.gref("FIN_IN", a)), num=True); c += 1
            int_col = c
            st(ws, r, c, 0, num=True, fill=COLOR["keyin"]); c += 1
            # 기타 = 재무활동 현금흐름을 뺀 나머지 배분 전부. 비현금 태그(NC)만
            # 담으면 그 계정에 붙은 **비현금 손익**(리스 해지 잡이익 같은 REV/EXP)과
            # 영업으로 표시한 이자지급(DIR)이 빠져 '미설명 차이' 로 떨어진다.
            # 숫자를 모르는 것이 아니라 칸이 좁아서 생기는 가짜 차이다.
            # 이자비용은 따로 세우므로 여기서 뺀다 (이중계상 방지).
            other = "+".join("%s!%s" % (chk, self.gref(g, a))
                             for g in ("DIR", "REV", "EXP", "WC",
                                       "NC_DR", "NC_CR") if g in self.COL)
            st(ws, r, c, "=ROUND((%s)/1000,0)-%s" % (other, A(int_col, r)),
               num=True); c += 1
            gap_col = c            # 미설명 차이. 확인 안 된 증감을 여기로 민다
            end_col = c + 1
            st(ws, r, gap_col, "=%s-(%s)"
               % (A(end_col, r),
                  "+".join(CL(x) + str(r) for x in range(2, gap_col))),
               num=True, fill=COLOR["review"]); c += 1
            st(ws, r, c, "=ROUND(%s!%s%d/1000,0)" % (sh, cur_col, a["wtb_row"]),
               num=True); c += 1
            terms = "+".join(CL(x) + str(r) for x in range(2, c - 1))
            st(ws, r, c, "=%s-%s%d" % (terms, CL(c - 1), r), num=True,
               fill=COLOR["check"])
            self._red_if_nonzero(ws, A(gap_col, r))
            r += 1
        ncol = len(cols)
        if r == first:
            st(ws, r, 1, "재무활동 부채 없음")
            r += 1
        st(ws, r, 1, "합계", bold=True, fill=COLOR["calc"])
        for c in range(2, ncol + 1):
            st(ws, r, c, "=SUM(%s%d:%s%d)" % (CL(c), first, CL(c), r - 1),
               num=True, bold=True, fill=COLOR["calc"])
        r += 1
        st(ws, r, 1, "차이 (0 이어야 함) 검증열 합계", bold=True, fill=COLOR["check"])
        st(ws, r, ncol, "=SUM(%s%d:%s%d)" % (CL(ncol), first, CL(ncol), r - 2),
           num=True, bold=True, fill=COLOR["check"])
        r += 1
        st(ws, r, 1, scrub("리스부채 이자비용은 CF검증 리스 블록의 2) 항목과 대사한다"),
           wrap=True, border=False)
        r += 1
        st(ws, r, 1, scrub("'기타' 는 재무활동 현금흐름과 이자비용을 뺀 나머지 배분 전부다. "
                           "비현금 대체(NC)뿐 아니라 그 계정에 붙은 비현금 손익(리스 해지 "
                           "잡이익 같은 것)과 영업으로 표시한 이자지급까지 담는다."),
           wrap=True, border=False)
        r += 1
        st(ws, r, 1, scrub("'미설명 차이' 는 그러고도 남는 것이다. 0 이 아니면 빨강으로 뜬다. "
                           "칸을 지우지 말고 원인을 찾아 0 으로 만든다. 남은 채로 주석을 "
                           "확정하지 않는다."),
           wrap=True, border=False, fill=COLOR["review"])
        r += 1
        st(ws, r, 1, scrub("공시는 '기타' 를 더 쪼개는 것이 보통이다. 예를 들어 "
                           "리스부채를 [신규취득 / 리스해지 / 리스변경 / 이자비용 / 기타] "
                           "다섯 칸으로 내기도 한다. 배분 태그를 그렇게 쪼개 두면 이 표가 바로 "
                           "공시 모양이 된다."),
           wrap=True, border=False)

        ws.sheet_view.showGridLines = False
        for i, w in ((1, 42), (2, 16), (3, 22), (4, 20), (5, 14), (6, 16), (7, 16),
                     (8, 14)):
            ws.column_dimensions[CL(i)].width = w
        return ws


def repair_defined_names(path):
    """openpyxl 이 거부하는 정의된이름을 걷어낸다.

    정산표의 정의된이름 값에 #N/A·#REF! 가 있으면 openpyxl 이 로드 자체를 거부한다
    ("could not assign names"). 수식이 깨진 실무 정산표에서 흔하다. 그 노드만
    지운다. 정규식으로 자르면 XML 이 깨지므로 파서를 쓴다.
    """
    import zipfile
    try:
        from lxml import etree
    except ImportError:
        return 0
    names, data = [], {}
    with zipfile.ZipFile(path, "r") as z:
        for i in z.infolist():
            names.append(i.filename)
            data[i.filename] = z.read(i.filename)
    if "xl/workbook.xml" not in data:
        return 0
    root = etree.fromstring(data["xl/workbook.xml"])
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    removed = 0
    for dn in root.findall(".//m:definedNames/m:definedName", ns):
        if "#N/A" in (dn.text or "") or "#REF!" in (dn.text or ""):
            dn.getparent().remove(dn)
            removed += 1
    if not removed:
        return 0
    for c in root.findall(".//m:definedNames", ns):
        if len(c) == 0:
            c.getparent().remove(c)
    data["xl/workbook.xml"] = etree.tostring(root, xml_declaration=True,
                                             encoding="UTF-8", standalone=True)
    tmp = path + ".dnfix"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, data[n])
    os.replace(tmp, path)
    return removed


def repair_external_links(path):
    """openpyxl 이 깨뜨린 외부링크 관계를 고친다.

    원본 정산표가 다른 통합문서를 참조하면(주석 파일 등) xl/externalLinks 가 생긴다.
    그 원본에 SharePoint 절대경로용 alternateUrls 가 들어 있으면 관계가 rId1·rId2
    둘인데, openpyxl 은 alternateUrls 를 버리면서 rels 에 rId2 만 남긴다. 그런데
    externalLink1.xml 은 여전히 r:id="rId1" 을 가리켜 끊어진 참조가 되고, 엑셀이
    파일을 열 때 "복구된 레코드: 외부 수식 참조" 경고를 낸다.

    외부참조 수식([1]BS!I33 같은 것)이 실제로 쓰이므로 링크를 지울 수는 없다.
    externalLink 이 가리키는 rId 로 관계 Id 를 맞춰 준다.
    """
    import re
    import zipfile
    names, data = [], {}
    with zipfile.ZipFile(path, "r") as z:
        for i in z.infolist():
            names.append(i.filename)
            data[i.filename] = z.read(i.filename)

    fixed = []
    for name in list(names):
        m = re.match(r"xl/externalLinks/(externalLink\d+)\.xml$", name)
        if not m:
            continue
        rels = "xl/externalLinks/_rels/%s.xml.rels" % m.group(1)
        if rels not in data:
            continue
        xml = data[name].decode("utf-8", "replace")
        want = re.findall(r'r:id="(rId\d+)"', xml)
        if not want:
            continue
        want = want[0]
        rx = data[rels].decode("utf-8", "replace")
        have = re.findall(r'Id="(rId\d+)"', rx)
        if want in have:
            continue
        # 관계가 하나뿐이면 그 Id 를 externalLink 이 가리키는 것으로 바꾼다
        if len(have) == 1:
            data[rels] = rx.replace('Id="%s"' % have[0],
                                    'Id="%s"' % want).encode("utf-8")
            fixed.append("%s: %s -> %s" % (m.group(1), have[0], want))

    if not fixed:
        return []
    tmp = path + ".fix"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, data[n])
    os.replace(tmp, path)
    return fixed


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--map", required=True)
    ap.add_argument("--out", default="")
    ap.add_argument("--alloc", action="append", default=[],
                    help="근거 있는 배분 JSON. 여러 번 줄 수 있다")
    ap.add_argument("--gate", choices=("strict", "mark"), default="mark",
                    help="strict: 차이가 0 이 아니면 파일을 만들지 않는다. "
                         "mark: 만들되 공시CF 를 미완성으로 표시한다")
    ap.add_argument("--gaap", help="cf_map 의 meta.gaap 대신 쓴다 (cf_run --basis 가 넘긴다)")
    a = ap.parse_args()

    cmap = load_json(a.map)
    if a.gaap:
        cmap.setdefault("meta", {})["gaap"] = a.gaap
    amap = load_account_map()
    src = cmap["source_file"]
    if not os.path.isabs(src):
        src = os.path.join(os.path.dirname(os.path.abspath(a.map)), src)
    out = a.out or cmap.get("output") or (os.path.splitext(src)[0] + "_CF.xlsx")

    base = os.path.dirname(os.path.abspath(a.map))
    entries = []
    direct_checks = {}
    for p in list(a.alloc) + list(cmap.get("alloc_files") or []):
        pp = p if os.path.isabs(p) else os.path.join(base, p)
        if not os.path.exists(pp):
            raise SystemExit("배분 파일이 없다: %s" % pp)
        doc = load_json(pp)
        # 배분 파일은 셋 중 아무거나 담을 수 있다 — allocations / direct_checks /
        # inputs. 선입력만 들어 있는 파일(cf_inputs_템플릿.json 을 채운 것)을
        # 같이 넘기는 것이 정상이므로 없는 키에 죽지 않는다.
        entries.extend(doc.get("allocations") or [])
        for c in (doc.get("direct_checks") or []):
            direct_checks[c["tag"]] = c

    shutil.copyfile(src, out)
    n = repair_defined_names(out)
    if n:
        print("깨진 정의된이름 %d개 제거 (openpyxl 로드용)" % n)
    wb = load_workbook(out)
    # 값(캐시)도 복구본에서 읽는다. 원본을 다시 열면 깨진 정의된이름 때문에
    # 그쪽에서 터진다. out 은 src 의 바이트 사본이라 캐시값은 같다.
    wbv = load_workbook(out, data_only=True)

    b = Builder(wb, wbv, cmap, amap)
    b.direct_checks = direct_checks
    b.read_wtb()

    # ------------------------------------------------------------------
    # 엑셀을 쓰기 전에 파이썬에서 숫자로 끝낸다. openpyxl 은 수식을 계산하지
    # 않으므로, 수식만 써넣으면 만든 사람이 결과를 못 본다. 그래서 검증을
    # 별도 시뮬레이터로 하면 빌더와 어긋나 거짓 PASS 가 난다.
    # ------------------------------------------------------------------
    eng = b.run_engine(entries)
    t = eng.totals()
    print(eng.report())
    print("")

    b.gate_ok = abs(t["차이"]) < 0.5
    if not b.gate_ok:
        print("=" * 66)
        print("3활동 합계와 현금 증감이 %s 만큼 어긋난다." % f"{t['차이']:,.0f}")
        print("미설명 잔액 %d건을 총괄표에 키인해야 현금흐름표가 완성된다."
              % len(eng.unexplained))
        print("=" * 66)
        if a.gate == "strict":
            os.remove(out)
            print("--gate strict 이므로 파일을 만들지 않았다. "
                  "틀린 현금흐름표가 완성된 것처럼 나가는 것을 막는다.")
            return 2

    b.build_cfcheck()
    b.build_disclosure()
    b.build_notes()

    for i, nm in enumerate([b.SN["disclosure"], b.SN["check"], b.SN["notes"]]):
        if nm in wb.sheetnames:
            wb.move_sheet(nm, offset=i - wb.sheetnames.index(nm))
    wb.save(out)
    for f in repair_external_links(out):
        print("외부링크 관계 복구: %s" % f)
    from cf_common import scrub_docprops
    scrub_docprops(out)

    print("산출: %s" % out)
    print("원본 미변경: %s" % src)
    print("생성 시트: %s / %s / %s"
          % (b.SN["disclosure"], b.SN["check"], b.SN["notes"]))
    for old, new in b.preserved:
        print("기존 시트 보존: %s -> %s" % (old, new))
    print("")
    print("기준 %s / %s" % (b.gaap, b.policy["method"]))
    print("합병승계 열 %s" % ("사용 (meta.has_merger = true)" if b.has_merger
                              else "미사용. 합병·사업결합이 있으면 cf_map 의 "
                                   "meta.has_merger 를 true 로 두고 다시 만든다"))
    print("계정 명세행 %d개" % len(b.accounts))
    print("")
    for g in ("EXP", "REV", "WC", "INV_OUT", "INV_IN", "FIN_OUT", "FIN_IN",
              "NC_DR", "NC_CR"):
        if b.tags[g]:
            print("  %-14s %s" % (amap["columns"][g]["label"],
                                  ", ".join(b.tags[g])))
    print("")
    print("리스 (CF검증 메인 열 '리스 관련 현금유출' 블록. 전 항목 키인)")
    if b.lease_rows:
        for acc, row, conv in b.lease_rows:
            print("  %-28s CF검증 %3d행  수정분개 %s"
                  % (acc, row, f"{conv:,.0f}" if abs(conv) > 0.5 else "없음"))
    else:
        print("  리스 관련 계정 없음")
    if b.db_rows:
        print("확정급여(DB) (컨버전 확인 대상)")
        for acc, row, conv in b.db_rows:
            print("  %-28s CF검증 %3d행  수정분개 %s"
                  % (acc, row, f"{conv:,.0f}" if abs(conv) > 0.5 else "없음"))
    other = [x for x in b.accounts if abs(x["conv"]) > 0.5
             and not (x["rule"] or {}).get("lease")
             and not (x["rule"] or {}).get("db")]
    if other:
        print("그 밖의 수정분개 계정")
        for x in other:
            print("  %-28s %s" % (x["account"], f"{x['conv']:,.0f}"))
    print("")
    if b.flags:
        from collections import Counter
        cnt = Counter(f["kind"] for f in b.flags)
        print("확인 목록 %d건 (CF검증 우측 '확인 목록' 블록)" % len(b.flags))
        for k, n in cnt.most_common():
            print("  %-12s %3d건" % (k, n))
        for f in b.flags:
            if f["kind"] in ("규칙 없음", "당좌차월"):
                print("  [%s] %s (행 %d)" % (f["kind"], f["account"], f["row"]))
    # 미완성이면 종료코드를 0 이 아니게 둔다. 파이프라인에서 그냥 통과하지 않게.
    return 0 if b.gate_ok else 1


if __name__ == "__main__":
    sys.exit(main())
