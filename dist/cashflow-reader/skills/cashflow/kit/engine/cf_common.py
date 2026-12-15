# -*- coding: utf-8 -*-
"""cashflow 스킬 공용 유틸. openpyxl 만 사용한다 (pandas 의존 없음)."""
import sys
import io
import os
import json
import re

# Windows 콘솔 cp949 에서 한글이 깨지지 않게.
# 새 TextIOWrapper 로 감싸면 앞의 래퍼가 수거되며 버퍼를 닫아 다른 모듈에서
# 'I/O operation on closed file' 이 난다. reconfigure 는 새 객체를 만들지 않는다.
for _s in ("stdout", "stderr"):
    _f = getattr(sys, _s, None)
    if _f is None:
        continue
    if (getattr(_f, "encoding", "") or "").lower().replace("-", "") == "utf8":
        continue
    try:
        _f.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        try:
            setattr(sys, _s, io.TextIOWrapper(_f.buffer, encoding="utf-8",
                                              errors="replace"))
        except Exception:
            pass

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_ROOT = os.path.dirname(HERE)
ACCOUNT_MAP_PATH = os.path.join(SKILL_ROOT, "references", "account_map.json")

FONT_NAME = "나눔바른고딕"
FONT_SIZE = 11
NUMFMT = "#,##0;[Red](#,##0);-"
NUMFMT_PCT = "0.00%"
NUMFMT_DATE = "yyyy-mm-dd"

COLOR = {
    "header_bg": "FF000000",
    "header_fg": "FFFFFFFF",
    "check": "FFFF00",      # 검증수식
    "fail": "FF0000",       # FAIL
    "warning": "F4B084",    # WARNING
    "review": "FFEB9C",     # REVIEW
    "info": "BDD7EE",       # INFO
    "pass": "C6EFCE",       # PASS
    "keyin": "FFF2CC",      # 키인(하드코딩)
    "calc": "DDEBF7",       # 산출(수식)
}


# ---------------------------------------------------------------- 파일 IO

def load_json(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def dump_json(obj, path):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    return path


def load_account_map():
    m = load_json(ACCOUNT_MAP_PATH)
    # 최장일치 우선
    m["rules"].sort(key=lambda r: len(r["pattern"]), reverse=True)
    return m


def open_wb(path, data_only=True):
    from openpyxl import load_workbook
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        raise SystemExit(
            "xls 형식은 지원하지 않는다. Excel 에서 xlsx 로 저장한 뒤 다시 실행할 것: %s" % path
        )
    return load_workbook(path, data_only=data_only, read_only=False)


# ---------------------------------------------------------------- 값 정규화

_NUM_CLEAN = re.compile(r"[,\s 　₩원]")
_DASHES = ("-", "‐", "–", "—", "−", "－")
_NEG_MARKS = ("△", "▲", "∆", "Δ", "-", "−", "－")


def parse_num(v):
    """셀 값을 실수로 읽는다. 못 읽으면 None 을 돌려준다 (0 으로 뭉개지 않는다).

    △·▲·∆·Δ·−(U+2212)·(1,234)·(-)1,234·1,234-·전각 숫자·단독 대시(= 0)를 처리한다.
    엔진(to_num)과 cf_wtb(num)가 이 함수 하나를 같이 쓴다. 두 곳의 규칙이 다르면
    cf_wtb 가 읽은 음수를 엔진이 0 으로 읽는다.
    """
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    import unicodedata
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    s = _NUM_CLEAN.sub("", s)
    if s in _DASHES:
        return 0.0
    neg = False
    if len(s) > 1 and s[-1] in ("-", "−") and s[0] not in _NEG_MARKS and s[0] != "(":
        neg, s = True, s[:-1]              # 1,234- (뒤에 붙는 음수 표기)
    while s:
        if s.startswith("(-)"):
            neg, s = True, s[3:]
        elif s.startswith("(") and s.endswith(")"):
            neg, s = True, s[1:-1]
        elif s[0] in _NEG_MARKS:
            neg, s = True, s[1:]
        elif s[0] == "+":
            s = s[1:]
        else:
            break
    if not s:
        return None
    if not re.fullmatch(r"(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?", s):
        return None
    val = float(s)
    return -val if (neg and val != 0.0) else val


def to_num(v):
    """셀 값을 숫자로. 괄호 음수, 삼각형(△), 콤마, 통화기호 처리. 못 읽으면 0.

    못 읽은 것을 알아야 하는 자리(정산표 잔액 칸)는 parse_num 을 쓰고 None 을 본다.
    """
    n = parse_num(v)
    return 0 if n is None else n


# 계정과목 앞 번호. 엔진과 cf_wtb 가 같은 규칙을 쓴다.
#   Ⅰ. / Ⅹ  . / Ⅱ (유니코드 로마자는 구두점이 없어도 번호다)
#   IX. / X) (영문 로마자는 구두점이 있어야 번호다. VAT예수금·IT자산·X-ray 는 계정명이다)
#   1. / 12) / (1) / [1]  (숫자는 구두점·괄호가 있어야 번호다. 3개월·1.5톤 은 계정명이다)
_ACCOUNT_PREFIX = re.compile(
    r"^\s*(?:"
    r"[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ]+\s*[.．)]?"
    r"|[IVX]+\s*[.．)](?!\s*[A-Za-z])"
    r"|\d+\s*[.．)](?!\s*\d)"
    r"|\(\d+\)"
    r"|\[\d+\]"
    r")\s*"
)
# 전각 영숫자·기호(U+FF01~FF5E)와 전각 공백만 반각으로 접는다. 전체 NFKC 는 ㈜·ㆍ 같은
# 글자까지 바꿔 화면에 찍히는 계정명이 달라지므로 쓰지 않는다.
_FULLWIDTH = {c: c - 0xFEE0 for c in range(0xFF01, 0xFF5F)}
_FULLWIDTH[0x3000] = 0x20


def fold_width(v):
    return str(v).translate(_FULLWIDTH)


def strip_account_prefix(v):
    """계정과목 앞의 번호(Ⅰ. / IX. / 1. / (1) / [1])를 한 번 떼어 낸다."""
    s = fold_width("" if v is None else v).replace(" ", " ")
    return _ACCOUNT_PREFIX.sub("", s, count=1)


def norm_account(v):
    """계정과목 정규화: 전각 접기, 앞 번호 제거, 공백 제거."""
    if v is None:
        return ""
    s = strip_account_prefix(str(v).strip())
    s = re.sub(r"\s+", "", s)
    return s


def fmt_date(v):
    import datetime
    if v is None:
        return ""
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, datetime.date):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    m = re.match(r"(\d{4})[-./년]?\s*(\d{1,2})[-./월]?\s*(\d{1,2})", s)
    if m:
        return "%s-%02d-%02d" % (m.group(1), int(m.group(2)), int(m.group(3)))
    return s


# ---------------------------------------------------------------- 계정 매칭

def is_cash_account(account, amap):
    a = norm_account(account)
    for ex in amap["cash_accounts"]["exclude"]:
        if norm_account(ex) in a:
            return False
    for inc in sorted(amap["cash_accounts"]["include"], key=len, reverse=True):
        if norm_account(inc) in a:
            return True
    return False


def match_rule(account, amap, gaap=None):
    """계정과목에 맞는 규칙 반환. 없으면 None. rules 는 최장일치 정렬되어 있다고 가정."""
    a = norm_account(account)
    if not a:
        return None
    for r in amap["rules"]:
        if r.get("gaap") and gaap and r["gaap"] != gaap:
            continue
        if norm_account(r["pattern"]) in a:
            return r
    return None


def resolve_activity(rule, gaap, policy):
    """규칙의 activity 가 정책 키면 정책값으로 치환."""
    act = rule.get("activity")
    if act and act.startswith("policy_"):
        key = act[len("policy_"):]
        if policy and key in policy:
            return policy[key]
        return None
    return act


def guess_side(account, amap):
    """BS 계정의 자산/부채/자본 추정. 규칙에 없으면 None."""
    r = match_rule(account, amap)
    if r and r.get("type") == "bs":
        return r.get("side")
    return None


# ---------------------------------------------------------------- 엑셀 서식

def style_cell(cell, *, bold=False, numfmt=None, fill=None, fg=None,
               align=None, wrap=False, border=False):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    cell.font = Font(name=FONT_NAME, size=FONT_SIZE, bold=bold,
                     color=(fg or "FF000000"))
    if numfmt:
        cell.number_format = numfmt
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    if align or wrap:
        cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if border:
        thin = Side(style="thin", color="FFBFBFBF")
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    return cell


def write_header(ws, row, headers, start_col=1):
    """표 머리행: 검은 바탕 + 흰 굵은 글씨."""
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        style_cell(c, bold=True, fill=COLOR["header_bg"], fg=COLOR["header_fg"],
                   align="center", wrap=True, border=True)
    return row + 1


def write_row(ws, row, values, *, numeric_cols=(), start_col=1, fill=None,
              bold=False, border=True):
    for i, v in enumerate(values):
        col = start_col + i
        c = ws.cell(row=row, column=col, value=v)
        nf = NUMFMT if (i in numeric_cols) else None
        if isinstance(v, str) and v.startswith("="):
            nf = NUMFMT if (i in numeric_cols) else nf
        style_cell(c, bold=bold, numfmt=nf, fill=fill, border=border,
                   align=("right" if i in numeric_cols else None))
    return row + 1


def write_check_row(ws, row, label, formula_cells, start_col=1, ncols=1):
    """`차이 (0 이어야 함)` 검증행. formula_cells 는 열오프셋->수식 dict."""
    c = ws.cell(row=row, column=start_col, value=label)
    style_cell(c, bold=True, fill=COLOR["check"], border=True)
    for off, f in formula_cells.items():
        cc = ws.cell(row=row, column=start_col + off, value=f)
        style_cell(cc, bold=True, numfmt=NUMFMT, fill=COLOR["check"],
                   border=True, align="right")
    return row + 1


def finalize_sheet(ws, widths=None, freeze=None):
    ws.sheet_view.showGridLines = False
    if freeze:
        ws.freeze_panes = freeze
    if widths:
        from openpyxl.utils import get_column_letter
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w


BANNED_CHARS = ["—", "→", "←", "⇒", "✓", "⚠", "⛔", "★", "•"]


def scrub(text):
    """하우스스타일: em-dash·화살표·이모지 제거."""
    if not isinstance(text, str):
        return text
    for ch in BANNED_CHARS:
        text = text.replace(ch, " ")
    return re.sub(r"\s{2,}", " ", text).strip()


# ---------------------------------------------------------------- 문서 속성

#: 본문·제1118호 표·주석이 같이 쓰는 운전자본 소계 줄 이름. 한 곳에서만 정한다
WC_LINE = "영업활동으로인한자산ㆍ부채의변동"


def scrub_docprops(path, application="Microsoft Excel", app_version="16.0300"):
    """산출 엑셀의 docProps/app.xml 에 남는 작성 도구 표기를 지운다.

    openpyxl 은 저장할 때마다 Application 에 자기 이름과 판 번호를 적는다. 조서를 받는 사람에게
    보일 필요가 없는 흔적이다. 다른 항목은 건드리지 않고 그 파일 하나만 바꿔 다시 묶는다.
    실패하면 원본을 그대로 둔다 (속성 때문에 산출물을 잃지 않는다).
    """
    import shutil
    import tempfile
    import zipfile
    app = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/'
           'extended-properties"><Application>%s</Application><AppVersion>%s</AppVersion>'
           '</Properties>' % (application, app_version))
    tmp = None
    try:
        with zipfile.ZipFile(path, "r") as zin:
            if "docProps/app.xml" not in zin.namelist():
                return False
            old = zin.read("docProps/app.xml").decode("utf-8", "replace")
            if "penpyxl" not in old:
                return False
            fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=os.path.dirname(os.path.abspath(path)))
            os.close(fd)
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = app.encode("utf-8") if item.filename == "docProps/app.xml" \
                        else zin.read(item.filename)
                    zout.writestr(item, data)
        shutil.move(tmp, path)
        return True
    except Exception:
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        return False

