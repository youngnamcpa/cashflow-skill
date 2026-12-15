# -*- coding: utf-8 -*-
"""재무제표 엑셀에서 정산표(WBS·WPL)와 cf_map.json 골격을 만든다. 판단은 하지 않는다.

회사가 정산표(WTB) 없이 재무상태표·손익계산서 파일만 줬을 때 쓴다. 손으로 정산표를 짜면
같은 함정에 매번 빠진다. 이 도구가 기계적으로 막는 것:

    · 잔액이 기초·기말 모두 0 인데 기중 거래가 있는 계정 (작업지시서 RULE-3)
      -> 분개장을 주면 그런 계정을 찾아 0/0 행으로 넣는다. 행이 없으면 배분할 자리가 없다
    · 현금및현금성자산 소계 행 -> 맨 위에 만든다 (없으면 기초현금이 0 으로 들어간다)
    · 총계·소계·「~ 계」 행 -> 뺀다 (명세행만 남긴다)
    · 재무상태표의 「당기순이익(손실)」 행 -> 자본 구획에 그대로 둔다(이미 미처분이익잉여금에 포함된 메모 행이면 뺀다)

쓰는 법

    python cf_wtb.py --fs 재무제표.xlsx --out 정산표.xlsx --map cf_map.json
    python cf_wtb.py --fs 재무제표.xlsx --journal 분개장.xlsx --schedule 전기말명세서.xlsx \
                     --basis kifrs1118 --out 정산표.xlsx --map cf_map.json

    시트 이름은 「재무상태표」「손익계산서」「제조원가명세서」를 찾는다. 다르면 --bs-sheet 등으로 준다.
    머리글 행에서 「계정과목」(없으면 「과목」) 열과 당기·전기 금액 열을 찾는다.
    구획(자산·부채·자본)은 첫 열들의 「자산」「부채」「자본」 표지 및 유동자산·유동부채·자본금·총계 경계로 가른다.

만든 뒤 할 일
    출력 끝의 「확인」 줄을 읽는다. cf_map.json 의 meta(회사명·기간 표기)를 확인하고,
    회사가 손익 계정을 묶어 표시하면 pl_tag_alias 를 더한다. 배분(cf_alloc.json)은 사람이 쓴다.

종료코드  0 만듦 / 1 대차나 총계가 안 맞음(파일은 만듦) / 2 입력을 못 읽음 (파일 안 만듦)
"""
from __future__ import unicode_literals

import argparse
import datetime
import json
import os
import re
import sys
import unicodedata
from collections import OrderedDict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "engine"))
sys.path.insert(0, HERE)

from cf_common import (load_account_map, norm_account, parse_num,          # noqa: E402
                       strip_account_prefix, style_cell, NUMFMT, scrub_docprops)

EPS = 0.5
TOTAL_WORDS = ("총계", "소계", "합계", "대차검증")
# 「기계」「누계」「설계」「회계」 등은 '계'로 끝나지만 합계 행이 아니다
NON_TOTAL_GYE = ("기계", "누계", "설계", "회계", "통계", "시계", "중계", "승계", "체계", "연계", "집계")
# 손익계산서의 계산 행(차감·소계). 명세행이 아니다.
PL_CALC = re.compile(
    r"^(매출총(이익|손실|손익)|영업(이익|손실|손익)|재무손익및법인세(비용)?차감전"
    r"|법인세(비용)?차감전|계속(영업|사업)|중단(영업|사업)"
    r"|총포괄|기타포괄(손익|이익|손실)$|지배기업(의)?소유주|비지배지분|주당|기본주당|희석주당)"
)
# 이름 앞의 번호(Ⅰ. / 1. / (1) / [1] / 가.) — 무리 머리줄인 경우가 많다
# 번호를 떼는 규칙은 엔진과 같은 함수(cf_common.strip_account_prefix)를 쓴다. 여기 두 식은
# 계층(로마자 = 최상위 무리)을 가를 때만 쓴다. 영문 로마자는 구두점이 있어야 번호다
# (VAT예수금·IT자산이 무리 머리로 잡히지 않게).
ROMAN_PREFIX = re.compile(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ]+\s*[.．)]?|[IVX]+\s*[.．)](?!\s*[A-Za-z]))\s*")


def _has_prefix(name):
    """이름 앞에 번호(Ⅰ. / 1. / (1) / [1])가 붙어 있는가."""
    t = str(name or "").replace("\u3000", " ").replace("\xa0", " ").strip()
    return bool(t) and strip_account_prefix(t) != t

TOP_GROUPS = {
    "유동자산", "비유동자산", "고정자산",
    "유동부채", "비유동부채", "고정부채",
    "자본금", "자본잉여금", "자본조정", "기타포괄손익누계액", "이익잉여금", "결손금",
    "지배기업의소유주에게귀속되는자본", "지배기업소유주지분", "비지배지분",
    "매출액", "매출", "영업수익", "매출원가", "영업비용",
    "판매비와관리비", "판관비", "영업외수익", "영업외비용",
    "기타수익", "기타비용", "기타영업수익", "기타영업비용",
    "금융수익", "금융비용", "기타영업외수익", "기타영업외비용",
}
SUB_GROUPS = {
    "당좌자산", "재고자산", "투자자산", "유형자산", "무형자산", "기타비유동자산",
}
GROUP_NAMES = TOP_GROUPS | SUB_GROUPS

CONTRA_PAT = re.compile(
    r"(대손충당금|평가충당금|감가상각누계|손상차손누계|상각누계|현재가치할인차금"
    r"|정부보조금|국고보조금|사채할인발행차금|전환권조정|신주인수권조정|할인발행차금)"
)
LIAB_ONLY_CONTRA_PAT = re.compile(r"(퇴직연금운용자산|퇴직연금운영자산|국민연금전환금)")
EQUITY_CONTRA_PAT = re.compile(r"(결손금|자기주식$|주식할인발행차금|감자차손|배당건설이자)")
NI_PAT = re.compile(r"(연결)?(당기|반기|분기)순(이익|손익|손실)")
NI_EXCL_PAT = re.compile(r"(주당|조정|귀속|지배|비지배)")


class InputError(Exception):
    pass


def W(s):
    sys.stdout.write(s + "\n")


def _u():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def _nows(s):
    return re.sub(r"\s+", "", str(s or ""))


def _bare(name):
    s = _nows(strip_account_prefix(str(name or "")))
    return s.strip("[]<>「」()")


def num(v):
    """셀 값을 실수로 읽는다. △·▲·∆·Δ·−·(1,234)·(-)1,234·단독 대시(- = 0)를 모두 처리한다.
    엔진과 같은 함수(cf_common.parse_num)다. 못 읽으면 None."""
    return parse_num(v)


def text(v):
    if v is None:
        return ""
    s = unicodedata.normalize("NFC", str(v)).replace("\u3000", " ").replace("\xa0", " ").strip()
    return s


def is_total(name):
    """이름만으로 아는 총계·소계·계산 행."""
    n = _bare(name)
    if not n:
        return False
    if any(w in n for w in TOTAL_WORDS):
        return True
    if n.endswith("계") and not n.endswith(NON_TOTAL_GYE):
        return True
    return bool(PL_CALC.search(n))


def find_sheet(wb, given, words):
    if given:
        if given not in wb.sheetnames:
            raise InputError("시트 '%s' 가 없다. 있는 시트: %s" % (given, ", ".join(wb.sheetnames)))
        return wb[given]
    for w in words:
        for n in wb.sheetnames:
            if w in _nows(n):
                return wb[n]
    return None


CUR_PAT = r"당기|당반기|당분기|당년|\(당\)|당\)|금액"
PRI_PAT = r"전기|전반기|전분기|전년|\(전\)|전\)"


def _col_rank(k):
    """같은 기간 열 후보가 여럿일 때 수정후·감사후 > 기본 > 수정전·감사전, 누적 > 기본 > 3개월 순으로 고른다."""
    adj = 2 if any(w in k for w in ("수정후", "감사후", "확정")) else (0 if any(w in k for w in ("수정전", "감사전")) else 1)
    cum = 2 if "누적" in k else (0 if "3개월" in k else 1)
    return (adj, cum)


def _col_has_numbers_below(ws, hdr_row, col_idx):
    rmax = min(ws.max_row, hdr_row + 30)
    for rr in range(hdr_row + 1, rmax + 1):
        if num(ws.cell(rr, col_idx).value) is not None:
            return True
    return False


def _header_token_with_subrow(ws, hdr_row, col_idx):
    """머리글 칸과 바로 아랫줄 보조 머리글(예: 3개월 / 누적 / 금액)을 합친 판정 문자열."""
    t1 = _nows(text(ws.cell(hdr_row, col_idx).value))
    t2 = ""
    if hdr_row + 1 <= ws.max_row:
        sub = _nows(text(ws.cell(hdr_row + 1, col_idx).value))
        if any(w in sub for w in ("3개월", "누적", "수정후", "수정전", "감사후", "감사전", "금액")):
            t2 = sub
    return t1 + t2


def _detect_outer_col(ws, hdr_row, col_idx, blocked_cols):
    """더존·위하고 표준재무제표처럼 한 기간이 [내역열, 합계/본열] 2열 병합으로 구성된 경우 오른쪽 본열을 찾는다."""
    if not col_idx:
        return None
    nxt = col_idx + 1
    if nxt > ws.max_column or nxt in blocked_cols:
        return None
    h_nxt = _nows(text(ws.cell(hdr_row, nxt).value))
    # 오른쪽 열에 다른 기간·항목 머리글이 박혀 있으면 단일 열 양식이다
    if h_nxt and h_nxt not in ("금액",):
        return None
    if hdr_row + 1 <= ws.max_row:
        sub_cur = _nows(text(ws.cell(hdr_row + 1, col_idx).value))
        sub_nxt = _nows(text(ws.cell(hdr_row + 1, nxt).value))
        if ("3개월" in sub_cur and "누적" in sub_nxt) or ("누적" in sub_cur and "3개월" in sub_nxt):
            return None
    if not _col_has_numbers_below(ws, hdr_row, nxt):
        return None
    # 실제로 내역열이 비어 있고 오른쪽 열에만 본 숫자가 있는 행(현금·외상매입금·총계·당기순이익 등)이 있는지 확인
    only_right = 0
    rmax = min(ws.max_row, hdr_row + 60)
    for rr in range(hdr_row + 1, rmax + 1):
        v1 = num(ws.cell(rr, col_idx).value)
        v2 = num(ws.cell(rr, nxt).value)
        if v1 is None and v2 is not None:
            only_right += 1
    return nxt if only_right >= 1 else None


def _pick_best_subcol(ws, hdr_row, base_col):
    """병합 머리글(예: 제26기 반기) 아래 행에 [3개월 | 누적] 이 나뉘어 있으면 누적 열을 고른다."""
    if not base_col or hdr_row + 1 > ws.max_row:
        return base_col
    sub1 = _nows(text(ws.cell(hdr_row + 1, base_col).value))
    if "3개월" in sub1 and base_col + 1 <= ws.max_column:
        h2 = _nows(text(ws.cell(hdr_row, base_col + 1).value))
        sub2 = _nows(text(ws.cell(hdr_row + 1, base_col + 1).value))
        if not h2 and "누적" in sub2:
            return base_col + 1
    return base_col


def find_header(ws, need_two_amounts=True, cols=None):
    """「계정과목」·「과목」 칸이 있는 첫 행. 금액 열은 그 오른쪽에서 당기·전기 표지로 고른다."""
    cols = cols or {}
    for r in range(1, min(ws.max_row, 30) + 1):
        vals = [text(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        acc = cols.get("account") or next((i + 1 for i, v in enumerate(vals) if _nows(v) == "계정과목"), None)             or next((i + 1 for i, v in enumerate(vals) if _nows(v) in ("과목", "계정")), None)
        if not acc:
            continue
        cur, pri = cols.get("cur"), cols.get("pri")
        cur_cands, pri_cands = [], []
        for i, v in enumerate(vals):
            c = i + 1
            if c <= acc or not v:
                continue
            k = _header_token_with_subrow(ws, r, c)
            if any(w in k for w in ("주석", "차변", "대변", "증감", "비율", "구성비")):
                continue
            rk = _col_rank(k)
            if re.search(PRI_PAT, k):
                pri_cands.append((-rk[0], -rk[1], c))
            elif re.search(CUR_PAT, k):
                cur_cands.append((-rk[0], -rk[1], c))
        if cur is None and cur_cands:
            cur = _pick_best_subcol(ws, r, sorted(cur_cands)[0][2])
        if pri is None and pri_cands:
            pri = _pick_best_subcol(ws, r, sorted(pri_cands)[0][2])
        if cur and (pri or not need_two_amounts):
            return r, acc, cur, pri, vals
        if cols.get("account") and cols.get("cur") and (cols.get("pri") or not need_two_amounts):
            return r, acc, cur, pri, vals
    return _find_header_fallback(ws, need_two_amounts=need_two_amounts, cols=cols)


def _infer_account_col_below(ws, hdr_row, max_col_exclusive):
    """머리글 행에 「계정과목」 글자가 비어 있을 때(DART XBRL·감사 워킹시트), 바로 아래 행들의 한글 과목 열을 찾는다."""
    best_c, best_hits = None, 0
    rmax = min(ws.max_row, hdr_row + 15)
    for c in range(1, max(1, max_col_exclusive)):
        hits = 0
        for rr in range(hdr_row + 1, rmax + 1):
            v = _nows(text(ws.cell(rr, c).value))
            if v and re.search(r"(자산|부채|자본|현금|매출|원가|이익|손실|영업|판관비|판매비)", v):
                hits += 1
        if hits > best_hits:
            best_hits = hits
            best_c = c
    return best_c if best_hits >= 1 else None


def _find_header_fallback(ws, need_two_amounts=True, cols=None):
    """DART XBRL(빈 과목칸 + 제N기/제N-1기·3개월/누적) 및 감사 워킹시트(수정후/FY연도) 보조 머리글 탐색."""
    cols = cols or {}
    for r in range(1, min(ws.max_row, 30) + 1):
        vals = [text(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 30) + 1)]
        if not any(vals):
            continue
        gi_cols = []
        for idx, v in enumerate(vals):
            k = _header_token_with_subrow(ws, r, idx + 1)
            if not _nows(v) or any(w in k for w in ("주석", "차변", "대변", "증감", "비율", "구성비")):
                continue
            m = re.search(r"제(\d+)(?:\([^)]*\))?기", k)
            if m:
                rk = _col_rank(k)
                gi_cols.append((int(m.group(1)), rk[0], rk[1], idx + 1))
        if len(gi_cols) >= (2 if need_two_amounts else 1):
            distinct_gi = sorted({g[0] for g in gi_cols}, reverse=True)
            if len(distinct_gi) >= (2 if need_two_amounts else 1):
                top_g = distinct_gi[0]
                cur_c = _pick_best_subcol(ws, r, sorted([x for x in gi_cols if x[0] == top_g], key=lambda t: (-t[1], -t[2], t[3]))[0][3])
                pri_c = None
                if len(distinct_gi) >= 2:
                    sec_g = distinct_gi[1]
                    pri_c = _pick_best_subcol(ws, r, sorted([x for x in gi_cols if x[0] == sec_g], key=lambda t: (-t[1], -t[2], t[3]))[0][3])
                has_num = _col_has_numbers_below(ws, r, cur_c) or (cur_c + 1 <= ws.max_column and _col_has_numbers_below(ws, r, cur_c + 1))
                if (not need_two_amounts or pri_c) and has_num:
                    first_amt_c = min(x[3] for x in gi_cols)
                    acc_c = cols.get("account") or _infer_account_col_below(ws, r, first_amt_c)
                    if acc_c and acc_c < min(cur_c, pri_c or cur_c):
                        return r, acc_c, cols.get("cur") or cur_c, cols.get("pri") or pri_c, vals

        yr_cols = []
        for idx, v in enumerate(vals):
            k = _header_token_with_subrow(ws, r, idx + 1)
            if not _nows(v) or any(w in k for w in ("주석", "차변", "대변", "증감", "비율", "변동", "구성비")):
                continue
            if "현재" in k and sum(1 for x in vals if x.strip()) <= 2:
                continue
            my = re.search(r"(20\d\d|19\d\d)", k)
            if my:
                yr = int(my.group(1))
                rk = _col_rank(k)
                yr_cols.append((yr, rk[0], rk[1], idx + 1))
        if len(yr_cols) >= (2 if need_two_amounts else 1):
            distinct_yrs = sorted({y for y, _, _, _ in yr_cols}, reverse=True)
            if len(distinct_yrs) >= (2 if need_two_amounts else 1):
                top_yr = distinct_yrs[0]
                cur_c = _pick_best_subcol(ws, r, sorted([x for x in yr_cols if x[0] == top_yr], key=lambda t: (-t[1], -t[2], t[3]))[0][3])
                pri_c = None
                if len(distinct_yrs) >= 2:
                    sec_yr = distinct_yrs[1]
                    pri_c = _pick_best_subcol(ws, r, sorted([x for x in yr_cols if x[0] == sec_yr], key=lambda t: (-t[1], -t[2], t[3]))[0][3])
                has_num = _col_has_numbers_below(ws, r, cur_c) or (cur_c + 1 <= ws.max_column and _col_has_numbers_below(ws, r, cur_c + 1))
                if (not need_two_amounts or pri_c) and has_num:
                    first_amt_c = min(x[3] for x in yr_cols)
                    acc_c = cols.get("account") or _infer_account_col_below(ws, r, first_amt_c)
                    if acc_c and acc_c < min(cur_c, pri_c or cur_c):
                        return r, acc_c, cols.get("cur") or cur_c, cols.get("pri") or pri_c, vals
    return None


def first_date(*cells):
    for v in cells:
        m = re.search(r"(20\d\d)[-.](\d\d)[-.](\d\d)", text(v))
        if m:
            return "%s-%s-%s" % m.groups()
    return None


_XSHEET_REF = re.compile(
    r"(?:'[^']+'|[A-Za-z0-9_가-힣.]+)!\$?[A-Z]{1,3}\$?\d*(?::\$?[A-Z]{1,3}\$?\d*)?"
)
_LOOKUP_FN = re.compile(r"\b(SUMIFS?|VLOOKUP|HLOOKUP|XLOOKUP|INDEX|MATCH)\s*\(", re.I)


def _is_formula_subtotal(wsf, r, c):
    """같은 시트 안에서 다른 행들을 더하는 수식이면 소계다.
    타 시트 참조(='시산표'!D15, =SUMIF('원장'!$F:$F,...))는 명세행 원천 링크이므로 소계로 보지 않는다.
    """
    if wsf is None or not c:
        return False
    v = wsf.cell(r, c).value
    if not (isinstance(v, str) and v.startswith("=")):
        return False
    if _LOOKUP_FN.search(v):
        return False
    cleaned = _XSHEET_REF.sub("", v)
    rows = {int(x) for x in re.findall(r"(?<![A-Za-z0-9_'])\$?[A-Z]{1,3}\$?(\d+)", cleaned)}
    return bool(rows) and rows != {r}


def _row_tier(x):
    """계층 깊이:
    1 = 로마자 최상위 무리(Ⅰ. 유동자산, Ⅰ. 자본금 등) 및 손익 계산 경계
    2 = 번호 중간 무리((1)·1.) 또는 번호 없는 상위 무리(유동자산·비유동자산·자본금·판매비와관리비 등)
    3 = 번호 없는 하위 무리(당좌자산·재고자산·투자자산·유형자산·무형자산·기타비유동자산)
    4 = 일반 명세 계정
    """
    if x.get("_calc_barrier"):
        return 1
    acct = x["account"]
    bare = _bare(acct)
    if ROMAN_PREFIX.match(acct):
        return 1
    if _has_prefix(acct) or bare in TOP_GROUPS:
        return 2
    if bare in SUB_GROUPS:
        return 3
    return 4


def drop_group_subtotals(rows, keys):
    """3단계 상향식(3 -> 2 -> 1) 소계 제거.
    'Ⅰ. 자본금'(1) 아래 번호 없는 '자본금'(2) 단일 명세가 있거나,
    번호 없는 '유동자산'(2) 아래 번호 없는 '재고자산'(3) 단일 명세가 있는 양식을 모두 정확히 처리한다.
    """
    dropped_names = []
    cur_rows = list(rows)
    for target_tier in (3, 2, 1):
        drop_idx = set()
        for i, x in enumerate(cur_rows):
            if x.get("_calc_barrier"):
                continue
            tier = _row_tier(x)
            if tier != target_tier:
                continue
            if x.get("_formula_sub"):
                # 수식 소계인 무리 머리. 합이 맞든 안 맞든 소계다. 결손금 머리만 부호 정합화가
                # 쓰도록 남긴다 (나중에 _formula_sub 로 걸러진다)
                if _bare(x["account"]) != "결손금":
                    drop_idx.add(i)
                continue
            if all(abs(x[k]) < EPS for k in keys):
                continue
            acc = {k: 0.0 for k in keys}
            j = i + 1
            while j < len(cur_rows) and cur_rows[j].get("section") == x.get("section"):
                nxt_tier = _row_tier(cur_rows[j])
                if nxt_tier <= target_tier:
                    break
                for k in keys:
                    acc[k] += cur_rows[j][k]
                j += 1
            if j > i + 1 and all(abs(acc[k] - x[k]) < EPS for k in keys):
                drop_idx.add(i)
        if drop_idx:
            for idx in sorted(drop_idx):
                dropped_names.append(cur_rows[idx]["account"])
            cur_rows = [r for idx, r in enumerate(cur_rows) if idx not in drop_idx]
    return cur_rows, dropped_names


def _indent_of(raw):
    """계정과목 칸의 앞 공백 수. 번호 없이 들여쓰기로만 계층을 나타내는 양식에 쓴다."""
    if raw is None:
        return 0
    t = str(raw).replace("\u3000", "  ").replace("\xa0", " ").replace("\t", "    ")
    return len(t) - len(t.lstrip(" "))


def drop_indent_subtotals(rows, keys):
    """들여쓰기 계층의 소계 제거. 아래에서 위로 본다.

    번호 없는 상위 계정(현금및현금성자산, 미처분이익잉여금) 바로 아래에 더 깊이 들여쓴 행들이 있고
    그 합이 모든 기간에서 상위 계정 금액과 같으면 상위 계정은 소계다. 합이 다르면 건드리지 않는다.
    시트에 들여쓰기가 없으면(전부 같은 깊이) 아무 일도 하지 않는다.
    """
    if len({x.get("_indent", 0) for x in rows}) < 2:
        return rows, []
    cur_rows, dropped = list(rows), []
    i = len(cur_rows) - 1
    while i >= 0:
        x = cur_rows[i]
        d = x.get("_indent", 0)
        if not all(abs(x[k]) < EPS for k in keys):
            acc = {k: 0.0 for k in keys}
            j = i + 1
            while j < len(cur_rows) and cur_rows[j].get("section") == x.get("section") \
                    and cur_rows[j].get("_indent", 0) > d:
                for k in keys:
                    acc[k] += cur_rows[j][k]
                j += 1
            if j > i + 1 and all(abs(acc[k] - x[k]) < EPS for k in keys):
                dropped.append(x["account"])
                del cur_rows[i]
        i -= 1
    return cur_rows, dropped


def _read_period_cell(ws, wsf, r, c_in, c_out, is_contra=False):
    """단일 열 또는 2열(내역열 c_in + 본열 c_out)에서 해당 행의 금액과 본열 소계 수식 여부를 읽는다."""
    if not c_in:
        return None, False
    v_in = num(ws.cell(r, c_in).value)
    if not c_out:
        return v_in, _is_formula_subtotal(wsf, r, c_in)
    v_out = num(ws.cell(r, c_out).value)
    # 더존 2열 차감계정: 내역열(c_in)에 충당금·누계액 양수가 있고 본열(c_out)에 순장부가액(=B42-B43)이 적힌 경우
    if is_contra and v_in is not None:
        return -abs(v_in), False
    # 차감계정의 내역열이 비고 본열에만 숫자가 있다. 바로 윗줄(본계정이나 다른 차감계정)이 내역열에만
    # 금액을 두고 본열을 비워 뒀으면, 이 본열 숫자는 차감계정 잔액이 아니라 윗줄까지의 순장부금액이다.
    # (그 기간에 보조금·충당금이 없었던 경우) 차감계정 잔액은 0 이다.
    if is_contra and v_in is None and v_out is not None and r > 1:
        p_in = num(ws.cell(r - 1, c_in).value)
        p_out = num(ws.cell(r - 1, c_out).value)
        if p_in is not None and p_out is None:
            return 0.0, False
    if v_in is not None and v_out is None:
        return v_in, _is_formula_subtotal(wsf, r, c_in)
    if v_in is None and v_out is not None:
        return v_out, _is_formula_subtotal(wsf, r, c_out)
    if v_in is not None and v_out is not None:
        # 두 열 모두 숫자가 있을 때 본열이 위 행과의 차감식(=B17-B18)이면 내역열이 자기 금액이다
        if wsf is not None:
            fv = wsf.cell(r, c_out).value
            if isinstance(fv, str) and fv.startswith("=") and "-" in fv:
                return (-abs(v_in) if is_contra else v_in), False
        return v_out, _is_formula_subtotal(wsf, r, c_out)
    return None, False


def _reconcile_contra_and_memo_rows(rows, totals):
    """1열 값 붙여넣기 양식에서 양수로 들어온 차감계정(대손충당금·감가상각누계액 등) 부호를 맞추고,
    자본의 '(당기순이익)' 중복 메모 행이 자본총계를 부풀리면 걷어낸다."""
    dropped_memo = []
    for sec in ("asset", "liability"):
        t = totals.get(sec)
        if not t:
            continue
        sec_rows = [x for x in rows if x["section"] == sec]
        sc = sum(x["cur"] for x in sec_rows)
        sp = sum(x["pri"] for x in sec_rows)
        if abs(sc - t[0]) <= EPS and abs(sp - t[1]) <= EPS:
            continue
        contras = [x for x in sec_rows if (CONTRA_PAT.search(_nows(x["account"])) or (sec == "liability" and LIAB_ONLY_CONTRA_PAT.search(_nows(x["account"])))) and (x["cur"] > 0 or x["pri"] > 0)]
        if contras:
            # 양수 차감계정을 음수로 뒤집었을 때 총계와 일치하면 확정
            dc = sum(2.0 * x["cur"] for x in contras if x["cur"] > 0)
            dp = sum(2.0 * x["pri"] for x in contras if x["pri"] > 0)
            if abs((sc - dc) - t[0]) <= EPS and abs((sp - dp) - t[1]) <= EPS:
                for x in contras:
                    if x["cur"] > 0:
                        x["cur"] = -x["cur"]
                    if x["pri"] > 0:
                        x["pri"] = -x["pri"]

    # 더존 표준재무제표의 양수 표기 'Ⅴ. 결손금' 무리 머리 및 '미처리결손금·자기주식' 부호 정합화
    eq_tot = totals.get("equity")
    if eq_tot:
        eq_rows_now = [x for x in rows if x["section"] == "equity"]
        # (a) 'Ⅴ. 결손금' 무리 머리가 하위 행(보험수리적손익 - 미처리결손금 등)의 역부호 합과 같으면 무리 머리를 빼고 결손금을 음수로
        for idx_e, x in enumerate(list(eq_rows_now)):
            if _bare(x["account"]) == "결손금" and _row_tier(x) <= 2 and (x["cur"] > 0 or x["pri"] > 0):
                kids = []
                for y in eq_rows_now[idx_e + 1:]:
                    if _row_tier(y) <= _row_tier(x):
                        break
                    kids.append(y)
                if kids:
                    def _signed_kid(y, k):
                        v = y[k]
                        return -abs(v) if (EQUITY_CONTRA_PAT.search(_bare(y["account"])) and v > 0) else v
                    sum_cur = sum(_signed_kid(y, "cur") for y in kids)
                    sum_pri = sum(_signed_kid(y, "pri") for y in kids)
                    if abs(sum_cur + x["cur"]) <= EPS and abs(sum_pri + x["pri"]) <= EPS:
                        rows = [r_ for r_ in rows if r_ is not x]
                        dropped_memo.append(x["account"])
                        for y in kids:
                            if EQUITY_CONTRA_PAT.search(_bare(y["account"])):
                                if y["cur"] > 0: y["cur"] = -y["cur"]
                                if y["pri"] > 0: y["pri"] = -y["pri"]
                        break
        # (b) 남은 양수 결손금·자기주식 명세행을 음수로 뒤집었을 때 자본총계와 맞으면 확정
        eq_rows_now = [x for x in rows if x["section"] == "equity"]
        sc_e = sum(x["cur"] for x in eq_rows_now)
        sp_e = sum(x["pri"] for x in eq_rows_now)
        if abs(sc_e - eq_tot[0]) > EPS or abs(sp_e - eq_tot[1]) > EPS:
            eq_cands = [x for x in eq_rows_now if EQUITY_CONTRA_PAT.search(_bare(x["account"])) and (x["cur"] > 0 or x["pri"] > 0)]
            if eq_cands:
                dc = sum(2.0 * x["cur"] for x in eq_cands if x["cur"] > 0)
                dp = sum(2.0 * x["pri"] for x in eq_cands if x["pri"] > 0)
                if abs((sc_e - dc) - eq_tot[0]) <= EPS and abs((sp_e - dp) - eq_tot[1]) <= EPS:
                    for x in eq_cands:
                        if x["cur"] > 0: x["cur"] = -x["cur"]
                        if x["pri"] > 0: x["pri"] = -x["pri"]

    # 자본의 당기순이익 메모 행(미처분이익잉여금 안에 이미 포함된 내역 표기) 중복 제거 (W7)
    eq_rows = [x for x in rows if x["section"] == "equity"]
    ni_memos = [x for x in eq_rows if NI_PAT.search(_nows(x["account"]))]
    if len(ni_memos) == 1:
        m = ni_memos[0]
        eq_tot = totals.get("equity")
        if eq_tot:
            sc = sum(x["cur"] for x in eq_rows)
            sp = sum(x["pri"] for x in eq_rows)
            if (abs(sc - eq_tot[0]) > EPS or abs(sp - eq_tot[1]) > EPS) and                abs((sc - m["cur"]) - eq_tot[0]) <= EPS and abs((sp - m["pri"]) - eq_tot[1]) <= EPS:
                rows = [x for x in rows if x is not m]
                dropped_memo.append(m["account"])
        else:
            a_cur = sum(x["cur"] for x in rows if x["section"] == "asset")
            l_cur = sum(x["cur"] for x in rows if x["section"] == "liability")
            e_cur = sum(x["cur"] for x in eq_rows)
            if abs(a_cur - l_cur - e_cur) > EPS and abs(a_cur - l_cur - (e_cur - m["cur"])) <= EPS:
                rows = [x for x in rows if x is not m]
                dropped_memo.append(m["account"])
    return rows, dropped_memo


def read_bs(ws, wsf=None, cols=None):
    h = find_header(ws, cols=cols)
    if not h:
        raise InputError("재무상태표 머리글(계정과목·당기·전기)을 못 찾았다: %s. --col-account --col-cur "
                         "--col-pri 로 열 번호를 준다" % ws.title)
    hr, ca, cc, cp, vals = h
    blocked = {c for c in (ca, cc, cp) if c}
    cc_out = None if (cols and cols.get("cur")) else _detect_outer_col(ws, hr, cc, blocked)
    if cc_out:
        blocked.add(cc_out)
    cp_out = None if (cols and cols.get("pri")) else _detect_outer_col(ws, hr, cp, blocked)

    rows, sec, totals, dropped = [], None, {}, []
    after_asset_total = False
    after_liab_total = False

    for r in range(hr + 1, ws.max_row + 1):
        marks = [_bare(ws.cell(r, c).value) for c in range(1, ca)]
        name = text(ws.cell(r, ca).value)
        bare = _bare(name)
        for m in [x for x in marks if x] + ([bare] if bare else []):
            if m in ("자산", "자산의부") or (sec is None and m in ("유동자산", "비유동자산", "당좌자산")):
                sec = "asset"
            elif m in ("부채", "부채의부") or (sec != "liability" and m in ("유동부채", "비유동부채")):
                sec = "liability"
            elif m in ("자본", "자본의부") or (sec != "equity" and m in ("자본금", "지배기업의소유주에게귀속되는자본", "지배기업소유주지분")):
                sec = "equity"
        if after_asset_total and sec == "asset" and bare and not bare.startswith("자산총계"):
            sec = "liability"
            after_asset_total = False
        if after_liab_total and sec == "liability" and bare and not bare.startswith("부채총계"):
            sec = "equity"
            after_liab_total = False

        is_contra = bool((sec in ("asset", "liability") and CONTRA_PAT.search(bare) or (sec == "liability" and LIAB_ONLY_CONTRA_PAT.search(bare))) and (cc_out is not None or cp_out is not None))
        cur, f_sub_cur = _read_period_cell(ws, wsf, r, cc, cc_out, is_contra=is_contra)
        pri, _ = _read_period_cell(ws, wsf, r, cp, cp_out, is_contra=is_contra)

        # 총계 행은 계정과목 열이 아니라 왼쪽 구분 열(예: A열 '자산총계')에 적히기도 한다 (W8)
        tot_label = bare or next((m for m in marks if "총계" in m), "")
        if tot_label and (cur is not None or pri is not None):
            if tot_label.startswith("자산총계"):
                totals["asset"] = (cur or 0.0, pri or 0.0)
                after_asset_total = True
            elif tot_label.startswith("부채총계"):
                totals["liability"] = (cur or 0.0, pri or 0.0)
                after_liab_total = True
            elif tot_label.startswith("자본총계"):
                totals["equity"] = (cur or 0.0, pri or 0.0)
            elif "부채" in tot_label and "자본" in tot_label and "총계" in tot_label:
                totals["le"] = (cur or 0.0, pri or 0.0)

        if not name or (cur is None and pri is None) or sec is None:
            continue
        if is_total(name):
            dropped.append(name)
            continue
        row = {"account": name, "section": sec, "cur": cur or 0.0, "pri": pri or 0.0,
               "_indent": _indent_of(ws.cell(r, ca).value)}
        if f_sub_cur:
            # 같은 시트의 다른 행을 더하는 수식 = 소계다. 다만 무리 머리(Ⅴ. 결손금 등)면 바로 버리지
            # 않는다. 버리면 위 무리(Ⅳ. 기타포괄손익누계액)의 경계가 사라져 그 머리가 소계로 안 잡히고,
            # 결손금 부호 정합화도 걸리지 않는다. 경계로 남겼다가 소계 제거·정합화 뒤에 뺀다.
            if _row_tier(row) >= 4:
                dropped.append(name)
                continue
            row["_formula_sub"] = True
        rows.append(row)

    rows, d2 = drop_group_subtotals(rows, ("cur", "pri"))
    rows, d2b = drop_indent_subtotals(rows, ("cur", "pri"))
    rows, d3 = _reconcile_contra_and_memo_rows(rows, totals)
    d4 = [x["account"] for x in rows if x.get("_formula_sub")]
    rows = [x for x in rows if not x.get("_formula_sub")]
    d2 = d2 + d2b + d4
    cur_end = first_date(vals[cc - 1])
    pri_end = first_date(vals[cp - 1]) if cp else None
    if not cur_end:
        # 머리글 칸에 날짜가 없으면 제목 줄(「제 5 기 2026년 12월 31일 현재」)에서 읽는다
        ends = title_end_dates(ws, hr)
        if ends:
            cur_end = ends[0]
            pri_end = pri_end or (ends[1] if len(ends) > 1 else None)
    return rows, {"cur_end": cur_end, "pri_end": pri_end,
                  "totals": totals, "dropped": dropped + d2 + d3}


def read_pl(ws, wsf=None, cols=None):
    h = find_header(ws, need_two_amounts=False, cols=cols)
    if not h:
        raise InputError("손익계산서 머리글(계정과목·당기)을 못 찾았다: %s. --pl-col-account --pl-col-cur 로 "
                         "열 번호를 준다" % ws.title)
    hr, ca, cc, cp, _v = h
    blocked = {c for c in (ca, cc, cp) if c}
    cc_out = None if (cols and cols.get("cur")) else _detect_outer_col(ws, hr, cc, blocked)

    raw_rows, ni, dropped = [], None, []
    for r in range(hr + 1, ws.max_row + 1):
        name = text(ws.cell(r, ca).value)
        if not name and ca > 1:
            for lc in range(ca - 1, 0, -1):
                cand_nm = text(ws.cell(r, lc).value)
                if cand_nm and NI_PAT.search(_nows(cand_nm)):
                    name = cand_nm
                    break
        if not name:
            continue
        v, f_sub = _read_period_cell(ws, wsf, r, cc, cc_out, is_contra=False)
        if v is None:
            continue
        clean_n = _nows(name)
        if NI_PAT.search(clean_n) and not NI_EXCL_PAT.search(clean_n):
            ni = (name, v)
            break  # 당기순이익 아래 기타포괄손익·총포괄이익·주당이익 행은 WPL 명세에 넣지 않는다 (W5)
        bare = _bare(name)
        if PL_CALC.search(bare):
            # 계산 행(매출총이익·영업이익 등)은 상위 무리 소계 판정의 경계로 먼저 두고 나중에 뺀다 (W6)
            raw_rows.append({"account": name, "cur": v, "section": "pl", "_calc_barrier": True})
            continue
        if is_total(name) or f_sub:
            dropped.append(name)
            continue
        raw_rows.append({"account": name, "cur": v, "section": "pl"})

    kept, d2 = drop_group_subtotals(raw_rows, ("cur",))
    kept, d2c = drop_inventory_roll(kept)
    d2 = d2 + d2c
    rows = []
    for x in kept:
        if x.get("_calc_barrier"):
            dropped.append(x["account"])
        else:
            rows.append(x)
    return rows, ni, dropped + d2


INV_ROLL = re.compile(r"(기초.*재고액|기말.*재고액|당기.*(매입액|제조원가)|타계정.*대체액|관세환급금)$")


def drop_inventory_roll(rows):
    """원가 한 줄(제품매출원가·원재료비) 바로 아래의 재고 증감 내역(기초 + 당기 - 기말)을 뺀다.

    내역 합(기말·타계정으로 대체는 차감)이 윗줄과 같을 때만 뺀다. 윗줄이 손익 계정이고 내역은
    계산 과정이다. 둘 다 남기면 원가가 두 번 들어간 손익 명세가 된다.
    """
    out, dropped, i = [], [], 0
    while i < len(rows):
        x = rows[i]
        out.append(x)
        j = i + 1
        kids = []
        while j < len(rows) and not rows[j].get("_calc_barrier") \
                and INV_ROLL.search(_bare(rows[j]["account"])):
            kids.append(rows[j])
            j += 1
        if len(kids) >= 2 and not x.get("_calc_barrier") and abs(x["cur"]) > EPS \
                and not INV_ROLL.search(_bare(x["account"])):
            plain = sum(k["cur"] for k in kids)
            signed = sum((-abs(k["cur"]) if re.search(r"(기말|타계정으로|관세환급)", _bare(k["account"]))
                          else k["cur"]) for k in kids)
            if abs(plain - x["cur"]) < EPS or abs(signed - x["cur"]) < EPS:
                dropped += [k["account"] for k in kids]
                i = j
                continue
        i += 1
    return out, dropped


def read_mc(ws):
    hr = None
    for r in range(1, min(ws.max_row, 30) + 1):
        if any(_nows(text(ws.cell(r, c).value)) in ("구분", "계정과목", "과목")
               for c in range(1, ws.max_column + 1)):
            hr = r
            break
    if not hr:
        return []
    out = []
    for r in range(hr + 1, ws.max_row + 1):
        name, v = text(ws.cell(r, 1).value), num(ws.cell(r, 2).value)
        if v is None and ws.max_column >= 3:
            v = num(ws.cell(r, 3).value)
        clean_n = _nows(name)
        if name and v is not None and not is_total(name) and "제조원가" not in clean_n \
                and "재공품" not in clean_n and "총제조" not in clean_n:
            out.append({"account": name, "cur": v, "section": "mc"})
    # 무리 머리(Ⅲ. 노무비, Ⅳ. 경비)와 그 내역이 함께 남으면 제조원가가 두 번 들어간다
    out, _d1 = drop_group_subtotals(out, ("cur",))
    out, _d2 = drop_inventory_roll(out)
    return [{"account": x["account"], "cur": x["cur"]} for x in out]


def zero_balance_active(journal_path, bs_names):
    """분개장에서 기초·기말이 0 인데 기중 거래가 있는 재무상태표 계정을 찾는다."""
    try:
        import cf_journal
    except Exception as e:                       # pragma: no cover
        W("    !! 분개장을 읽는 모듈을 못 불렀다: %s" % e)
        return []
    vouchers, chart, opening, _meta = cf_journal.read_journal(journal_path)
    kinds = chart if isinstance(chart, dict) else {}
    turn = OrderedDict()
    for v in vouchers:
        for l in v["lines"]:
            t = turn.setdefault(l["account"], [0.0, 0.0])
            t[0] += float(l.get("dr") or 0.0)
            t[1] += float(l.get("cr") or 0.0)
    have = {norm_account(n) for n in bs_names}
    out = []
    for a, (dr, cr) in turn.items():
        kind = {"asset": "자산", "liability": "부채", "equity": "자본"}.get(kinds.get(norm_account(a)))
        if kind is None:
            continue
        if norm_account(a) in have:
            continue
        op = float((opening or {}).get(norm_account(a), (opening or {}).get(a, 0.0)) or 0.0)
        nat = 1 if kind == "자산" else -1
        close = op + nat * (dr - cr)
        if abs(op) < EPS and abs(close) < EPS and (dr > EPS or cr > EPS):
            out.append({"account": a, "section": {"자산": "asset", "부채": "liability",
                                                   "자본": "equity"}[kind],
                        "cur": 0.0, "pri": 0.0, "dr": dr, "cr": cr})
    return out


PL_WORDS = re.compile(r"(비용|수익|손실|이익|매출|원가|상각비|비|료|세금과공과|손익|환입|차손|차익)$")


def zero_balance_from_ledger(ledger_path, bs_names, amap):
    """총계정원장에서 정산표에 없는데 기중 차변·대변이 같은 금액으로 움직인 재무상태표 계정을 찾는다."""
    import cf_gross
    led = cf_gross.read_ledger(ledger_path)
    have = {norm_account(n) for n in bs_names}
    rules = amap.get("rules") or []
    out, maybe = [], []
    for nm, e in led.items():
        k = norm_account(nm)
        if not k or k in have or e["dr"] < EPS or abs(e["dr"] - e["cr"]) > EPS:
            continue
        if PL_WORDS.search(k):
            continue
        rule = next((r for r in rules if norm_account(r["pattern"]) in k), None)
        side = (rule or {}).get("side") if (rule or {}).get("type") == "bs" else None
        if side in ("asset", "liability", "equity"):
            out.append({"account": nm, "section": side, "cur": 0.0, "pri": 0.0,
                        "dr": e["dr"], "cr": e["cr"]})
        else:
            maybe.append((nm, e["dr"]))
    return out, maybe


def period_labels(*sheets):
    """제목 줄의 「제21기 반기 2026.01.01 ~ 06.30」에서 당기·전기 기간 문구를 만든다."""
    pat = re.compile(r"제\s*(\d+)\s*기\s*(반기|분기|1분기|3분기)?\s*"
                     r"(\d{4})[.-](\d{1,2})[.-](\d{1,2})\s*~\s*(?:(\d{4})[.-])?(\d{1,2})[.-](\d{1,2})")
    for ws in sheets:
        if ws is None:
            continue
        for r in range(1, 6):
            for c in range(1, 4):
                m = pat.search(text(ws.cell(r, c).value))
                if not m:
                    continue
                n, kind, y1, m1, d1, y2, m2, d2 = m.groups()
                y2 = y2 or y1
                kind = (kind + " ") if kind else ""

                def lab(no, ya, yb):
                    return "제%d기 %s%s.%02d.%02d ~ %s.%02d.%02d" % (
                        no, kind, ya, int(m1), int(d1), yb, int(m2), int(d2))
                return (lab(int(n), y1, y2),
                        lab(int(n) - 1, str(int(y1) - 1), str(int(y2) - 1)))
    return "", ""


_KDATE = re.compile(r"(20\d\d|19\d\d)\s*[년.\-/]\s*(\d{1,2})\s*[월.\-/]\s*(\d{1,2})\s*일?")
_ENTITY = re.compile(r"((?:주식회사|㈜|\(주\))\s*[^\s:：()]+|[^\s:：()]+\s*(?:주식회사|㈜|\(주\)))")


def _title_cells(ws, upto):
    for r in range(1, max(1, min(upto, 12)) + 1):
        for c in range(1, min(ws.max_column, 10) + 1):
            t = text(ws.cell(r, c).value)
            if t:
                yield t


def title_end_dates(ws, hdr_row):
    """머리글 위 제목 줄에서 기간 말일을 읽는다 (큰 날짜부터). 한 칸에 날짜가 둘이면(부터~까지) 뒤의 것."""
    ends = []
    for t in _title_cells(ws, hdr_row):
        ds = _KDATE.findall(t)
        if not ds:
            continue
        y, m, d = ds[-1]
        if 1 <= int(m) <= 12 and 1 <= int(d) <= 31:
            ends.append("%s-%02d-%02d" % (y, int(m), int(d)))
    return sorted(set(ends), reverse=True)


def period_labels_korean(*sheets):
    """「제 5 기 2026년 1월 1일부터 2026년 12월 31일까지」 꼴의 제목 줄에서 기간 문구를 만든다."""
    pat = re.compile(r"제\s*(\d+)\s*(?:\(\s*[당전]\s*\))?\s*기\s*(반기|1분기|3분기|분기)?")
    found = {}
    for ws in sheets:
        if ws is None:
            continue
        for t in _title_cells(ws, 10):
            m = pat.search(t)
            ds = _KDATE.findall(t)
            if not m or len(ds) < 2:
                continue
            (y1, m1, d1), (y2, m2, d2) = ds[0], ds[1]
            kind = (m.group(2) + " ") if m.group(2) else ""
            found.setdefault(int(m.group(1)), "제%d기 %s%s.%02d.%02d ~ %s.%02d.%02d" % (
                int(m.group(1)), kind, y1, int(m1), int(d1), y2, int(m2), int(d2)))
        if found:
            break
    if not found:
        return "", ""
    n = max(found)
    return found[n], found.get(n - 1, "")


def entity_from(ws):
    for t in _title_cells(ws, 8):
        t = re.sub(r"^\s*(회사명|회 사 명|법인명)\s*[:：]\s*", "", t)
        m = _ENTITY.search(t)
        if m and "재무" not in m.group(0) and "현재" not in m.group(0):
            return m.group(0).strip()
    return ""


RE_PAT = re.compile(r"(이익잉여금|결손금|미처분|미처리|이월)")


def settle_loss_sign(ni, bs):
    """「당기순손실」을 양수로 적는 양식의 부호를 정한다. (ni, 안내 문구, 못 정했는가)

    이름에 '손실'만 있고(이익·손익 없음) 금액이 양수면 손실 금액을 양수로 적은 것일 수 있다.
    재무상태표 이익잉여금(결손금) 증감 방향으로 정한다. 줄었으면 손실이므로 음수로 바꾼다.
    늘었거나 방향을 알 수 없으면 추측하지 않고 알린다(못 정함 = 종료코드 1).
    """
    if not ni:
        return ni, None, False
    n = _nows(ni[0])
    if "순손실" not in n or re.search(r"(이익|손익)", n) or ni[1] <= 0:
        return ni, None, False
    re_rows = [x for x in bs if x["section"] == "equity" and RE_PAT.search(_bare(x["account"]))]
    d = sum(x["cur"] - x["pri"] for x in re_rows)
    amt = "{:,.0f}".format(ni[1])
    if re_rows and d < -EPS:
        return (ni[0], -ni[1]), ("「%s」이 양수 %s 로 적혀 있다. 이익잉여금(결손금)이 %s 줄었으므로 손실로 보고 "
                                 "-%s 로 넣었다" % (text(ni[0]), amt, "{:,.0f}".format(-d), amt)), False
    if re_rows and d > EPS:
        # 이름이 「당기순손실」이면 손실일 가능성이 크다. 결손 보전·감자차익 대체로 결손금이 줄어
        # 이익잉여금이 늘 수도 있으므로 이익으로 추정하지 않고 묻는다
        return ni, ("!! 「%s」이 양수 %s 인데 이익잉여금(결손금)은 %s 늘었다. 이름은 손실이고 잉여금은 늘어 "
                    "부호를 정하지 않았다. 결손 보전·감자차익 대체가 있었는지 본다. 손실이면 만들어진 정산표 WPL 의 "
                    "금액을 음수로 고친 뒤 쓴다" % (text(ni[0]), amt, "{:,.0f}".format(d))), True
    return ni, ("!! 「%s」이 양수 %s 로 적혀 있는데 이익잉여금(결손금) 증감으로 손실 여부를 정하지 못했다. "
                "손실이면 만들어진 정산표 WPL 의 금액을 음수로 고친 뒤 쓴다" % (text(ni[0]), amt)), True


_PL_PLUS = re.compile(r"(매출액?$|매출$|수익|이익|차익|환입|수입|^매출|잡이익)")
_PL_MINUS_FIRST = re.compile(r"(원가|비용|손실|차손|상각|비$|료$|세$|법인세|기부금|수수료)")


def pl_sign_check(pl, ni):
    """손익 명세행을 이름으로 수익(+)·비용(-)으로 갈라 더한 값이 당기순이익과 같은지 본다.

    같지 않아도 막지 않는다(이름으로 가른 부호는 추정이다). 다만 크게 다르면 소계 행이 명세에
    남았을 수 있으므로 알린다. 예: 「제품매출원가」와 그 재고 증감 내역이 함께 남은 경우.
    """
    if not pl or not ni:
        return None
    tot = 0.0
    for x in pl:
        b = _bare(x["account"])
        if _PL_MINUS_FIRST.search(b) and not re.search(r"(이익|차익|환입)$", b):
            tot -= x["cur"]
        elif _PL_PLUS.search(b):
            tot += x["cur"]
        else:
            tot -= x["cur"]
    if abs(tot - ni[1]) <= max(EPS, 0.005 * max(abs(ni[1]), 1.0)):
        return None
    return ("손익 명세행을 이름으로 수익·비용으로 갈라 더하면 %s 인데 당기순이익은 %s 다. 음수로 적힌 차감 "
            "행이나 소계 행이 WPL 에 남았는지 본다 (추정 점검이다. 막지 않는다)"
            % ("{:,.0f}".format(tot), "{:,.0f}".format(ni[1])))


def main():
    _u()
    ap = argparse.ArgumentParser(description="재무제표에서 정산표와 cf_map.json 골격을 만든다")
    ap.add_argument("--fs", required=True, help="재무제표 엑셀 (재무상태표·손익계산서 시트)")
    ap.add_argument("--bs-sheet")
    ap.add_argument("--pl-sheet")
    ap.add_argument("--mc-sheet")
    ap.add_argument("--journal", help="분개장 엑셀. 주면 잔액 0 인 거래 계정을 찾고 journal 블록을 쓴다")
    ap.add_argument("--schedule", help="전기말 계정별잔액명세서 (journal 블록에 넣는다)")
    ap.add_argument("--ledger", help="총계정원장 엑셀. 분개장이 없을 때 잔액 0 인 거래 계정을 여기서 찾는다")
    ap.add_argument("--entity")
    ap.add_argument("--cash-account", action="append", default=[],
                    help="사전에 없는 현금및현금성자산 계정 이름 (기업자유예금, CMA 등). 여러 번 줄 수 있다. "
                         "현금 소계에 넣고 cf_map.json 의 cash_accounts 에 적는다")
    ap.add_argument("--col-account", type=int, help="재무상태표 계정과목 열 번호 (A=1). 머리글을 못 읽을 때만 준다")
    ap.add_argument("--col-cur", type=int, help="재무상태표 당기말 금액 열 번호")
    ap.add_argument("--col-pri", type=int, help="재무상태표 전기말 금액 열 번호")
    ap.add_argument("--pl-col-account", type=int, help="손익계산서 계정과목 열 번호. 재무상태표와 열 위치가 다를 때")
    ap.add_argument("--pl-col-cur", type=int, help="손익계산서 당기 금액 열 번호")
    ap.add_argument("--basis", default="kifrs", help="kifrs | kifrs1118 | kgaap (meta.gaap, 제1118호는 meta.basis)")
    ap.add_argument("--out", required=True, help="만들 정산표 엑셀")
    ap.add_argument("--map", required=True, help="만들 cf_map.json")
    a = ap.parse_args()

    try:
        from openpyxl import Workbook, load_workbook
    except ImportError:
        W("openpyxl 이 없다. 키트 폴더의 설치.py 를 먼저 돌린다 (맥 홈브루 파이썬이면 설치.py --전용환경).\n"
          "설치.py 마지막 줄의 「kit 명령에 쓸 파이썬」으로 이 명령을 다시 돌린다")
        return 2
    try:
        src = load_workbook(a.fs, data_only=True)
        srcf = load_workbook(a.fs, data_only=False)
    except Exception as e:
        W("재무제표 파일을 못 열었다: %s" % e)
        return 2
    cols = {k: v for k, v in (("account", a.col_account), ("cur", a.col_cur), ("pri", a.col_pri)) if v}
    pl_cols = {k: v for k, v in (("account", a.pl_col_account), ("cur", a.pl_col_cur)) if v}
    try:
        wbs = find_sheet(src, a.bs_sheet, ("재무상태표", "대차대조표", "재무상태"))
        wpl = find_sheet(src, a.pl_sheet, ("포괄손익계산서", "손익계산서", "손익"))
        wmc = find_sheet(src, a.mc_sheet, ("제조원가명세서", "제조원가"))
        if wbs is None or wpl is None:
            raise InputError("재무상태표·손익계산서 시트를 못 찾았다. --bs-sheet --pl-sheet 로 준다. 있는 시트: %s"
                             % ", ".join(src.sheetnames))
        bs, dates = read_bs(wbs, srcf[wbs.title], cols)
        pl, ni, pl_dropped = read_pl(wpl, srcf[wpl.title], pl_cols)
    except InputError as e:
        W(str(e))
        return 2
    mc = read_mc(wmc) if wmc is not None else []
    ni, ni_note, ni_unsure = settle_loss_sign(ni, bs)
    W("[1] 재무상태표 %s: 명세행 %d개 (자산 %d · 부채 %d · 자본 %d)"
      % (wbs.title, len(bs), sum(1 for x in bs if x["section"] == "asset"),
         sum(1 for x in bs if x["section"] == "liability"),
         sum(1 for x in bs if x["section"] == "equity")))
    W("    손익계산서 %s: 명세행 %d개, 당기순이익 %s" % (
        wpl.title, len(pl), ("%s %s" % (ni[0], "{:,.0f}".format(ni[1]))) if ni else "못 찾음 !!"))
    if ni_note:
        W("    " + ni_note)
    if wmc is not None:
        W("    제조원가명세서 %s: %d행" % (wmc.title, len(mc)))
    drop_all = dates["dropped"] + pl_dropped
    if drop_all:
        W("    소계·계산 행으로 보고 뺀 것 %d개: %s%s" % (len(drop_all), ", ".join(drop_all[:12]),
                                                   " …" if len(drop_all) > 12 else ""))
    tot_bad = []
    for key, lab in (("asset", "자산총계"), ("liability", "부채총계"), ("equity", "자본총계")):
        t = dates["totals"].get(key)
        if not t:
            continue
        sc = sum(x["cur"] for x in bs if x["section"] == key)
        sp = sum(x["pri"] for x in bs if x["section"] == key)
        if abs(sc - t[0]) > EPS or abs(sp - t[1]) > EPS:
            tot_bad.append("%s 당기 %s · 전기 %s 인데 명세행 합은 %s · %s" % (
                lab, "{:,.0f}".format(t[0]), "{:,.0f}".format(t[1]), "{:,.0f}".format(sc), "{:,.0f}".format(sp)))
    for m in tot_bad:
        W("    !! %s — 소계 행이 섞였거나 명세행이 빠졌다. 정산표를 고친다" % m)
    # 원본 재무제표가 스스로 맞는지 따로 본다. 원본이 어긋나 있으면 키트가 아니라 원본을 고칠 일이다
    src_gap = []
    t_a, t_le = dates["totals"].get("asset"), dates["totals"].get("le")
    if t_a and not t_le and dates["totals"].get("liability") and dates["totals"].get("equity"):
        t_le = tuple(dates["totals"]["liability"][i] + dates["totals"]["equity"][i] for i in (0, 1))
    if t_a and t_le:
        for i, lab in ((1, "전기말"), (0, "당기말")):
            if abs(t_a[i] - t_le[i]) > EPS:
                src_gap.append("%s 자산총계 %s · 부채및자본총계 %s (차이 %s)" % (
                    lab, "{:,.0f}".format(t_a[i]), "{:,.0f}".format(t_le[i]),
                    "{:,.0f}".format(t_a[i] - t_le[i])))
    for m in src_gap:
        W("    !! 원본 재무제표 자체가 대차가 안 맞는다: %s. 추출이 아니라 원본의 문제다. 단수차이면 "
          "원본에서 조정 계정에 반영하고, 작업 중인 파일이면 확정본을 받는다" % m)

    added = []
    if a.journal:
        added = zero_balance_active(a.journal, [x["account"] for x in bs])
        for x in added:
            W("[2] 잔액이 기초·기말 0 인데 기중 거래가 있다: %s (차변 %s / 대변 %s) -> 0/0 행을 넣었다"
              % (x["account"], "{:,.0f}".format(x["dr"]), "{:,.0f}".format(x["cr"])))
        if not added:
            W("[2] 잔액 0 인 거래 계정: 없음")
        for x in added:
            idx = max((i for i, y in enumerate(bs) if y["section"] == x["section"]), default=len(bs) - 1)
            bs.insert(idx + 1, x)
    elif a.ledger:
        added, maybe = zero_balance_from_ledger(a.ledger, [x["account"] for x in bs], load_account_map())
        for x in added:
            W("[2] 원장: 정산표에 없는데 기중 차변 %s · 대변 %s 로 같게 움직였다: %s -> 0/0 행을 넣었다"
              % ("{:,.0f}".format(x["dr"]), "{:,.0f}".format(x["cr"]), x["account"]))
            idx = max((i for i, y in enumerate(bs) if y["section"] == x["section"]), default=len(bs) - 1)
            bs.insert(idx + 1, x)
        for nm, v in maybe:
            W("    확인: %s 도 차변·대변이 %s 로 같다. 재무상태표 계정이면 정산표에 0/0 행을 넣는다" % (nm, "{:,.0f}".format(v)))
        if not added and not maybe:
            W("[2] 원장: 잔액 0 인 거래 계정 없음")
    else:
        W("[2] 분개장·원장을 주지 않아 잔액 0 인 거래 계정은 못 찾았다. --ledger 로 원장을 준다")

    amap = load_account_map()
    ca = amap["cash_accounts"]

    mine = {norm_account(x) for x in a.cash_account}

    def is_cash(n):
        k = norm_account(n)
        if k in mine:
            return True
        if any(norm_account(x) in k for x in ca["exclude"]):
            return False
        return any(norm_account(x) in k for x in ca["include"])

    def deposit_like(n):
        import unicodedata
        k = unicodedata.normalize("NFKC", norm_account(n)).upper()
        if any(norm_account(x) in norm_account(n) for x in ca["exclude"]):
            return False
        return any(w in k for w in ("예금", "적금", "환매조건부", "양도성예금", "수시입출", "발행어음")) \
            or bool(re.search(r"(?<![A-Z])(CMA|MMF|MMT|MMW|MMDA|RP|CD)(?![A-Z])", k))

    wb = Workbook()
    ws = wb.active
    ws.title = "WBS"
    cur_lab = "당기말 %s" % (dates.get("cur_end") or "")
    pri_lab = "전기말 %s" % (dates.get("pri_end") or "")
    for c, v in enumerate(("계정과목", pri_lab.strip(), cur_lab.strip()), 1):
        style_cell(ws.cell(1, c, v), bold=True)
    cash = [x for x in bs if x["section"] == "asset" and is_cash(x["account"])]
    ws.cell(2, 1, "현금및현금성자산 소계")
    r = 3
    sec_rows = {}
    cash_rows = []
    for x in bs:
        if x["section"] not in sec_rows:
            sec_rows[x["section"]] = r
        ws.cell(r, 1, x["account"])
        ws.cell(r, 2, x["pri"])
        ws.cell(r, 3, x["cur"])
        if x in cash:
            cash_rows.append(r)
        r += 1
    last_bs = r - 1
    for c, col in ((2, "B"), (3, "C")):
        ws.cell(2, c, "=" + "+".join("%s%d" % (col, x) for x in cash_rows) if cash_rows else 0)
    ws.cell(r + 1, 1, "대차 검증 (자산 - 부채 - 자본) — 0 이어야 함")
    for c in (2, 3):
        tot = {s: sum((x["pri"] if c == 2 else x["cur"]) for x in bs if x["section"] == s)
               for s in ("asset", "liability", "equity")}
        ws.cell(r + 1, c, tot["asset"] - tot["liability"] - tot["equity"])
    for row in ws.iter_rows(min_row=2, min_col=2, max_col=3):
        for cell in row:
            cell.number_format = NUMFMT
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 20

    w2 = wb.create_sheet("WPL")
    style_cell(w2.cell(1, 1, "계정과목"), bold=True)
    style_cell(w2.cell(1, 2, "당기"), bold=True)
    rr = 2
    for x in pl:
        w2.cell(rr, 1, x["account"])
        w2.cell(rr, 2, x["cur"]).number_format = NUMFMT
        rr += 1
    ni_name = (ni[0] if ni else "당기순이익")
    w2.cell(rr, 1, ni_name)
    w2.cell(rr, 2, ni[1] if ni else 0).number_format = NUMFMT
    last_pl = rr
    w2.column_dimensions["A"].width = 34
    w2.column_dimensions["B"].width = 20
    if mc:
        w3 = wb.create_sheet("WMC")
        style_cell(w3.cell(1, 1, "계정과목"), bold=True)
        style_cell(w3.cell(1, 2, "당기"), bold=True)
        for i, x in enumerate(mc, 2):
            w3.cell(i, 1, x["account"])
            w3.cell(i, 2, x["cur"]).number_format = NUMFMT
        w3.column_dimensions["A"].width = 34
    wb.properties.creator = "현금흐름표 작성키트"
    wb.properties.lastModifiedBy = None
    wb.save(a.out)
    scrub_docprops(a.out)

    out_dir = os.path.dirname(os.path.abspath(a.map))

    def rel(p):
        try:
            return os.path.relpath(os.path.abspath(p), out_dir)
        except ValueError:
            return os.path.abspath(p)

    g = a.basis.lower()
    labels = period_labels(wpl, wbs)
    if not labels[0]:
        labels = period_labels_korean(wpl, wbs)
    meta = [("entity", a.entity or entity_from(wbs)),
            ("cur_end", dates.get("cur_end") or ""),
            ("pri_end", dates.get("pri_end") or ""),
            ("cur_period_label", labels[0]), ("pri_period_label", labels[1]),
            ("gaap", "kgaap" if "gaap" in g and "k" in g else "kifrs")]
    if "1118" in g:
        meta.append(("basis", "kifrs1118"))
    cmap = OrderedDict([
        ("source_file", rel(a.out)),
        ("meta", OrderedDict(meta)),
        ("wtb_bs", OrderedDict([("sheet", "WBS"), ("first_row", 3), ("last_row", last_bs),
                                ("col_account", 1), ("col_cur", 3), ("col_pri", 2),
                                ("cash_subtotal_row", 2),
                                ("section_rows", sec_rows)])),
        ("wtb_pl", OrderedDict([("sheet", "WPL"), ("first_row", 2), ("last_row", last_pl),
                                ("col_account", 1), ("col_cur", 2), ("net_income_account", ni_name)])),
    ])
    if a.cash_account:
        cmap["cash_accounts"] = list(a.cash_account)
    if mc:
        cmap["wtb_mc"] = OrderedDict([("sheet", "WMC"), ("first_row", 2), ("last_row", len(mc) + 1),
                                      ("col_account", 1), ("col_cur", 2)])
    if a.journal:
        j = OrderedDict([("file", rel(a.journal))])
        if a.schedule:
            j["schedule"] = rel(a.schedule)
        j["gate"] = "fail"
        cmap["journal"] = j
    with open(a.map, "w", encoding="utf-8") as f:
        json.dump(cmap, f, ensure_ascii=False, indent=1)

    bad = [ws.cell(r + 1, c).value for c in (2, 3)]
    W("[3] 정산표: %s  (WBS %d행, 현금 계정 %s)" % (a.out, max(0, last_bs - 2),
                                               ", ".join(x["account"] for x in cash) or "못 찾음 !!"))
    W("    cf_map: %s" % a.map)
    balanced = all(abs(v or 0) < EPS for v in bad)
    ok = bool(bs) and (ni is not None) and balanced and not tot_bad and not ni_unsure
    if not bs or ni is None:
        reason = "!! 명세행 또는 당기순이익을 못 찾았다"
    elif ok:
        reason = "OK"
    elif balanced and tot_bad:
        reason = ("명세행 기준으로는 맞는다. !! 다만 위의 원본 소계·총계가 명세행 합과 다르다. 원본 소계 "
                  "수식의 범위나 저장된 값(재계산 안 된 파일)을 확인한다")
    elif balanced and ni_unsure:
        reason = "명세행 기준으로는 맞는다. !! 다만 당기순손실의 부호를 정하지 못했다 (위 안내)"
    elif src_gap and not tot_bad:
        reason = "!! 0 이 아니다. 명세행 합은 원본 총계와 같다. 원본 재무제표 자체의 차이다 (위 안내)"
    else:
        reason = "!! 0 이 아니다. 구획·소계 행을 본다"
    W("    대차 검증 전기말 %s · 당기말 %s  %s" % ("{:,.0f}".format(bad[0]), "{:,.0f}".format(bad[1]), reason))
    pl_gap = pl_sign_check(pl, ni)
    W("확인")
    ask = [x["account"] for x in bs if x["section"] == "asset" and not is_cash(x["account"])
           and deposit_like(x["account"])]
    for nm in ask:
        W("  · !! 예금성 계정 「%s」이 현금 목록에도 제외 목록에도 없다. 현금및현금성자산이면 "
          "--cash-account \"%s\" 를 붙여 다시 만든다. 금융상품이면 그대로 두고 cf_alloc.json 에 투자활동 "
          "배분을 적는다 (그대로 두면 cf_run 이 멈추고 묻는다)" % (text(nm), _nows(nm)))
    if labels[0]:
        W("  · 기간 표기: 당기 「%s」, 전기 「%s」 (제목 줄에서 읽었다. 다르면 cf_map.json meta 를 고친다)"
          % labels)
    else:
        W("  · meta 의 기간 표기(cur_period_label·pri_period_label)를 채운다. 반기면 전기 표기도 반기다")
    W("  · 당기순이익 행: %s. 재무상태표에 당기순이익 행이 따로 있으면 엔진이 거기에 붙인다" % ni_name)
    if not dict(meta).get("entity"):
        W("  · 회사명을 제목 줄에서 못 읽었다. cf_map.json meta.entity 를 채운다 (또는 --entity)")
    if not dict(meta).get("cur_end"):
        W("  · 기준일을 못 읽었다. cf_map.json meta.cur_end·pri_end 를 yyyy-mm-dd 로 채운다")
    if pl_gap:
        W("  · " + pl_gap)
    if not a.journal and not a.ledger:
        W("  · 잔액 0 인 거래 계정은 원장으로 찾는다 (--ledger 총계정원장.xlsx)")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
