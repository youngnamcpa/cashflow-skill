# -*- coding: utf-8 -*-
"""전기 공시 현금흐름표를 DART 에서 받아 '당기에 채워야 할 자리'를 식별한다.

왜 필요한가
    현금흐름표의 회계정책(이자·배당·법인세를 어느 활동에 두는가, 순액으로 낼 것인가,
    표시항목 이름을 무엇으로 쓰는가)은 장부 어디에도 없다. 전기 공시 현금흐름표에만
    있다. 제1007호 문단 31 은 매 기간 일관성을 요구하므로 전기를 못 보면 당기를
    확정할 수 없다. 지시서 0-2-1 장이 이것을 선입력으로 강제하는데, 그 답의 상당
    부분을 이 도구가 자동으로 채운다.

무엇을 하는가
    1. DART 에서 전기 공시 재무제표를 받아 현금흐름표(sj_div=CF)만 뽑는다
    2. 표시항목을 영업·투자·재무로 갈라 회계정책을 추론한다
    3. 당기 작업파일(cf_work.json)과 대조해 아직 안 채운 자리를 식별한다
    4. 현금흐름 관련 주석 제목을 찾아 당기에도 써야 할 주석을 목록으로 낸다
    5. 결과를 JSON 과 엑셀 시트('전기공시CF')로 낸다

인증키 — **이용자 본인 것을 쓴다**
    이 키트에는 인증키가 들어 있지 않다. 받는 사람이 본인 명의로 발급해 등록한다.

        python dart_cf.py --set-key

    opendart.fss.or.kr 에서 무료로 발급한다 (40자). 등록하면 홈 폴더의
    ~/.dart_key 에 저장된다. **키트 폴더 안에는 저장하지 않는다.** 폴더를 통째로
    남에게 넘겨도 키는 따라가지 않는다.

    찾는 순서: --key 인자 / --key-file / 환경변수 DART_API_KEY / ~/.dart_key.
    --key 인자는 셸 기록에 남으니 권하지 않는다. 키는 화면·로그·산출물 어디에도
    찍지 않는다.

실행
    python dart_cf.py --find "회사이름"
    python dart_cf.py --corp "회사이름" --year 2024 --reprt 11011 --fs OFS \
                      --out-json dart_cf.json --out-xlsx 산출물.xlsx --work cf_work.json
    python dart_cf.py --corp-code 00000000 --year 2024 --notes

종료코드
    0 성공 / 1 조회 결과 없음 / 2 입력·인증 오류
"""
from __future__ import unicode_literals

import argparse
import io
import json
import os
import re
import sys
import zipfile
from collections import OrderedDict

from urllib.request import urlopen, Request
from urllib.parse import urlencode
from urllib.error import HTTPError, URLError

# 키트 공통 서식 (engine/cf_common.py 와 같은 값). 이 파일은 단독으로도 돌아야 해서 옮겨 적는다
FONT_NAME, FONT_SIZE = "나눔바른고딕", 11
NUMFMT = "#,##0;[Red](#,##0);-"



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

def W(s):
    sys.stdout.write(s)
    sys.stdout.flush()

def _utf8_stdout():
    """콘솔 한글이 깨지지 않게 한다.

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

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = "https://opendart.fss.or.kr/api/"
TIMEOUT = 30

# DART 상태코드. 원문 메시지만 두면 원인을 못 찾는다.
STATUS = {
    "000": "정상",
    "010": "등록되지 않은 인증키다. opendart.fss.or.kr 에서 발급받는다",
    "011": "사용할 수 없는 인증키다. 계정 상태를 확인한다",
    "012": "접근할 수 없는 IP 다",
    "013": "조회 결과가 없다. 사업연도·보고서코드·재무제표구분(OFS/CFS)을 확인한다",
    "014": "파일이 존재하지 않는다",
    "020": "요청 제한을 초과했다. 하루 20,000건이다",
    "021": "조회할 수 있는 회사 개수를 초과했다",
    "100": "필드에 부적절한 값이 있다",
    "101": "부적절한 접근이다",
    "800": "시스템 점검 중이다",
    "900": "정의되지 않은 오류다",
    "901": "사용자 계정의 개인정보보유기간이 만료되었다",
}

REPRT = OrderedDict([("11011", "사업보고서"), ("11012", "반기보고서"),
                     ("11013", "1분기보고서"), ("11014", "3분기보고서")])


# ─────────────────────────────────────────────────────────────── 인증키
def read_key_file(path):
    try:
        with io.open(path, encoding="utf-8-sig") as fh:
            for line in fh:
                v = line.strip()
                if v and not v.startswith("#"):
                    return v
    except OSError:
        pass
    return None


def find_key(cli_key, key_file=None):
    """키를 찾는다. 어디서 왔는지는 알려주되 값은 절대 찍지 않는다.

    홈 폴더를 키트 폴더보다 먼저 본다. 키트 폴더가 OneDrive·공유 드라이브에
    올라가 있는 경우가 많아서다. 키 파일은 동기화되지 않는 곳에 두는 게 낫다.
    """
    if cli_key:
        return cli_key.strip(), "--key 인자"
    if key_file:
        v = read_key_file(key_file)
        if v:
            return v, "--key-file %s" % os.path.basename(key_file)
        raise Fail("키 파일을 읽지 못했다: %s" % key_file)
    env = os.environ.get("DART_API_KEY")
    if env and env.strip():
        return env.strip(), "환경변수 DART_API_KEY"
    v = read_key_file(os.path.join(os.path.expanduser("~"), ".dart_key"))
    if v:
        return v, "~/.dart_key"
    local = os.path.join(HERE, "dart_key.txt")
    v = read_key_file(local)
    if v:
        # 이 폴더는 통째로 배포된다. 여기에 키를 두면 같이 나간다.
        sys.stdout.write(
            "!! 인증키가 키트 폴더 안에 있다: %s\n"
            "   이 폴더는 통째로 배포된다. 키가 같이 나간다.\n"
            "   %s 로 옮기고 이 파일은 지운다.\n"
            % (local, os.path.join(os.path.expanduser("~"), ".dart_key")))
        return v, "dart_key.txt (배포 폴더 안 — 옮길 것)"
    return None, None


KEY_HOME = os.path.join(os.path.expanduser("~"), ".dart_key")


def setup_key():
    """이용자 본인의 인증키를 홈 폴더에 저장한다.

    키는 **표준입력으로만** 받는다. --key 인자로 주면 셸 기록에 남는다.
    배포 폴더가 아니라 홈 폴더에 쓴다. 폴더를 남에게 넘겨도 키는 따라가지 않는다.
    """
    sys.stdout.write(
        "DART 인증키 등록\n"
        "  1) https://opendart.fss.or.kr 에서 본인 명의로 무료 발급 (40자)\n"
        "  2) 아래에 붙여넣고 엔터\n"
        "키를 입력하세요: ")
    sys.stdout.flush()
    try:
        v = sys.stdin.readline().strip()
    except Exception:
        v = ""
    if not v:
        sys.stdout.write(
            "\n입력이 없다. 대화형이 아닌 환경이면 직접 파일을 만든다.\n"
            "  메모장으로 %s 를 만들고 첫 줄에 키만 적는다\n"
            "  (메모장 저장 시 파일 형식을 '모든 파일' 로 바꿔야 .txt 가 안 붙는다)\n"
            % KEY_HOME)
        return 2
    if len(v) < 20 or not re.match(r"^[0-9A-Za-z]+$", v):
        sys.stdout.write("\n키 형식이 아니다. 40자 영숫자여야 한다\n")
        return 2
    with io.open(KEY_HOME, "w", encoding="utf-8") as f:
        f.write("# DART 인증키. 본인 것이다. 공유하지 말 것\n")
        f.write(v + "\n")
    try:
        os.chmod(KEY_HOME, 0o600)
    except Exception:
        pass
    sys.stdout.write("\n저장했다: %s  (키는 화면에 찍지 않는다)\n" % KEY_HOME)
    return 0


def no_key_message():
    return (
        "DART 인증키가 없다. **이용자 본인 키를 등록해야 한다.**\n"
        "\n"
        "  1) https://opendart.fss.or.kr 에서 본인 명의로 무료 발급한다 (40자)\n"
        "  2) 아래 중 하나로 등록한다\n"
        "\n"
        "     python dart_cf.py --set-key            대화형으로 입력받아 저장\n"
        "     메모장으로 %s 를 만들고 첫 줄에 키만 적는다\n"
        "     또는 환경변수 DART_API_KEY 를 설정한다\n"
        "\n"
        "키는 홈 폴더에 저장되고 이 키트 폴더에는 들어가지 않는다. 키트를 남에게\n"
        "넘겨도 키는 따라가지 않는다. 키를 채팅창이나 명령 인자로 붙여넣지 않는다.\n"
        "그러면 대화 기록과 셸 기록에 남는다.\n" % KEY_HOME)


def mask(text, key):
    """예외 메시지에 키가 섞여 나가지 않게 지운다."""
    if key and text:
        text = text.replace(key, "***")
    return text


# ─────────────────────────────────────────────────────────────── 호출
def call(path, key, **params):
    params["crtfc_key"] = key
    url = BASE + path + "?" + urlencode(params)
    req = Request(url, headers={"User-Agent": "cf-kit/1.0"})
    try:
        with urlopen(req, timeout=TIMEOUT) as r:
            return r.read()
    except HTTPError as e:
        body = mask(e.read()[:300].decode("utf-8", "replace"), key)
        raise Fail("DART HTTP %s: %s" % (e.code, body))
    except URLError as e:
        raise Fail("DART 에 접속하지 못했다: %s. 사내망 프록시를 확인한다"
                   % mask(str(e.reason), key))


def call_json(path, key, **params):
    body = call(path, key, **params).decode("utf-8", "replace")
    try:
        doc = json.loads(body)
    except ValueError:
        raise Fail("DART 응답이 JSON 이 아니다: %s" % mask(body[:200], key))
    st = str(doc.get("status", ""))
    if st and st != "000":
        raise Fail("DART status %s — %s"
                   % (st, STATUS.get(st, doc.get("message", ""))), soft=(st == "013"))
    return doc


def unzip_or_fail(raw, key, what):
    """DART 는 오류일 때도 200 으로 응답한다. zip 이 아니면 상태코드를 읽어 알린다.

    키가 틀리면 corpCode.xml 이 zip 이 아니라 오류 본문을 준다. 그대로 zipfile 에
    넣으면 BadZipFile 로 죽고 원인이 안 보인다.
    """
    if raw[:2] != b"PK":
        body = mask(raw[:400].decode("utf-8", "replace"), key)
        m = re.search(r"status[^0-9]{0,6}([0-9]{3})", body)
        code = m.group(1) if m else ""
        raise Fail("받지 못했다 [%s]. DART status %s — %s"
                   % (what, code or "?", STATUS.get(code, body[:140])),
                   soft=(code == "013"))
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        return "".join(z.read(n).decode("utf-8", "replace") for n in z.namelist())


class Fail(Exception):
    def __init__(self, msg, soft=False):
        Exception.__init__(self, msg)
        self.soft = soft          # soft=True 는 '자료 없음'. 종료코드 1


# ─────────────────────────────────────────────────────────── 고유번호
def corp_index(key, refresh=False):
    """고유번호 목록. 1MB 남짓이라 받아서 캐시한다."""
    # 배포 폴더에 캐시를 쌓으면 그대로 남에게 나간다. 홈 폴더에 둔다.
    cache = os.path.join(os.path.expanduser("~"), ".dart_corp_index.json")
    if os.path.exists(cache) and not refresh:
        with io.open(cache, encoding="utf-8") as f:
            return json.load(f)
    raw = call("corpCode.xml", key)
    xml = unzip_or_fail(raw, key, "고유번호 목록")
    out = []
    for m in re.finditer(r"<list>(.*?)</list>", xml, re.S):
        blk = m.group(1)

        def g(tag):
            mm = re.search(r"<%s>(.*?)</%s>" % (tag, tag), blk, re.S)
            return (mm.group(1).strip() if mm else "")

        out.append({"corp_code": g("corp_code"), "corp_name": g("corp_name"),
                    "stock_code": g("stock_code")})
    with io.open(cache, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False)
    return out


def simplify(s):
    return re.sub(r"[\s()㈜\(주\)주식회사]", "", s or "")


def find_corp(key, name):
    idx = corp_index(key)
    n = simplify(name)
    hits = [c for c in idx if n and n in simplify(c["corp_name"])]
    # 상장사를 먼저, 이름이 짧은 것을 먼저 (정확 일치가 위로 온다)
    hits.sort(key=lambda c: (c["stock_code"] == "", len(c["corp_name"])))
    return hits


# ────────────────────────────────────────────────────────── 현금흐름표
ACT = OrderedDict([("영업활동", "OP"), ("투자활동", "INV"), ("재무활동", "FIN")])
# 활동 머리(소계) 줄. 「영업활동으로 인한 자산·부채의 변동」은 머리가 아니다 — '현금' 이 있어야 한다
ACT_HEAD = r"^(영업|투자|재무)활동.{0,12}현금(흐름|$)"
SUB_HEAD = r"현금유[입출]액$"
GEN_SUB = r"영업에서.{0,4}창출된|영업으로부터.{0,6}창출된"

# 회계정책이 드러나는 표시항목. 회사마다 이름이 달라 넉넉히 잡는다.
POLICY_PAT = OrderedDict([
    ("이자의 수취", r"이자.{0,4}(수취|수입|수령)|(수취|수입).{0,4}이자"),
    ("이자의 지급", r"이자.{0,4}지급|지급.{0,4}이자"),
    ("배당금의 수취", r"배당.{0,6}(수취|수입|수령)|(수취|수입).{0,4}배당"),
    ("배당금의 지급", r"배당.{0,6}지급|지급.{0,6}배당"),
    ("법인세의 납부", r"법인세.{0,6}(납부|지급|환급)"),
])
NET_PAT = r"순증감|순증가|순감소|순액"

# 현금흐름과 직결된 주석. 제목으로 찾는다.
NOTE_PAT = OrderedDict([
    ("현금및현금성자산", r"현금.{0,4}및.{0,4}현금성자산"),
    ("비현금거래", r"비현금|현금의?\s*유[입출].{0,6}없는.{0,4}거래|현금흐름.{0,4}없는"),
    ("재무활동 부채의 변동", r"재무활동.{0,10}(부채|변동)"),
    ("현금흐름표", r"현금흐름표"),
    ("사용이 제한된 예금", r"사용이?제한된?[^.]{0,10}(금융상품|예금|현금|자산)"),
])


def norm_nm(s):
    return re.sub(r"\s+", "", (s or "")).strip()


def to_num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):        # 엑셀에서 읽은 숫자 칸 (보관한 전기 공시 파일)
        return float(v)
    v = str(v or "").strip().replace(",", "")
    if v in ("", "-"):
        return None
    neg = v.startswith("(") and v.endswith(")")
    if neg:
        v = v[1:-1]
    try:
        n = float(v)
    except ValueError:
        return None
    return -n if neg else n


def extract_cf(rows):
    """sj_div=CF 행만 뽑아 활동 구간을 붙인다.

    DART 는 활동 구분을 따로 주지 않는다. 표시 순서(ord)대로 내려가면서 구간
    머리글을 만나면 그 아래를 그 활동으로 본다. 공시 원문의 표시 순서가 곧
    활동 구조라는 사실에 기댄다.
    """
    cf = [r for r in rows if (r.get("sj_div") or "").upper() == "CF"]

    def okey(r):
        try:
            return int(r.get("ord") or 0)
        except (TypeError, ValueError):
            return 0

    cf.sort(key=okey)
    act, out = None, []
    for r in cf:
        nm = norm_nm(r.get("account_nm"))
        # 세 활동 밖으로 나온 줄부터는 활동을 비운다. 재무활동이 아니다.
        if re.search(TAIL_PAT, nm):
            act = None
        for k, code in ACT.items():
            if nm.startswith(k) or (k in nm and "현금흐름" in nm):
                act = code
                break
        out.append({
            "ord": r.get("ord"),
            "account_nm": (r.get("account_nm") or "").strip(),
            "account_detail": (r.get("account_detail") or "").strip(),
            "activity": act,
            "thstrm_nm": r.get("thstrm_nm"),
            "thstrm": to_num(r.get("thstrm_amount")),
            "frmtrm_nm": r.get("frmtrm_nm"),
            "frmtrm": to_num(r.get("frmtrm_amount")),
        })
    return out


KOR = {"OP": "영업", "INV": "투자", "FIN": "재무"}


def infer_policy(lines):
    """이자·배당·법인세가 어느 활동에 있는지 읽어낸다."""
    pol, where = OrderedDict(), OrderedDict()
    for label, pat in POLICY_PAT.items():
        for ln in lines:
            if re.search(pat, norm_nm(ln["account_nm"])) and ln["activity"]:
                pol[label] = KOR.get(ln["activity"], ln["activity"])
                where[label] = ln["account_nm"]
                break
    net = [ln["account_nm"] for ln in lines
           if re.search(NET_PAT, norm_nm(ln["account_nm"]))]
    return pol, where, net


# ────────────────────────────────── 비상장: 감사보고서 원문에서 뽑기
def find_audit_report(key, corp_code, year, consolidated=False):
    """그 사업연도의 감사보고서 접수번호를 찾는다.

    비상장 외부감사 대상 회사는 정형 재무제표 API(fnlttSinglAcntAll)에 안 잡힌다.
    그래도 감사보고서 원문은 전자공시에 올라간다. 그쪽에서 현금흐름표를 읽는다.
    """
    doc = call_json("list.json", key, corp_code=corp_code,
                    bgn_de="%d0101" % (int(year)), end_de="%d1231" % (int(year) + 2),
                    page_count="100")
    want = "연결감사보고서" if consolidated else "감사보고서"
    best = None
    for it in doc.get("list") or []:
        nm = (it.get("report_nm") or "").strip()
        if not nm.startswith(want):
            continue
        if consolidated is False and nm.startswith("연결"):
            continue
        if ("%s." % year) not in nm:          # '감사보고서 (2024.12)'
            continue
        if best is None or (it.get("rcept_dt") or "") < (best.get("rcept_dt") or ""):
            best = it
    return best


def cf_from_document(key, rcept_no):
    """감사보고서 원문의 현금흐름표 표를 읽는다.

    DART 원문은 셀이 <TE> 이고 ADELIM 이 열 번호다. 우리나라 재무제표는 금액을
    '내역' 과 '소계' 두 열로 쪼개 쓰므로, 라벨 뒤의 숫자 열을 반으로 갈라 앞이
    당기, 뒤가 전기다. 열이 둘뿐인 서식도 같은 규칙으로 처리된다.
    """
    text = unzip_or_fail(call("document.xml", key, rcept_no=rcept_no), key, "공시 원문")
    tables = re.findall(r"<TABLE\b.*?</TABLE>", text, re.S | re.I)
    cand = [t for t in tables if "영업활동" in t and "재무활동" in t]
    if not cand:
        raise Fail("감사보고서 원문에서 현금흐름표 표를 찾지 못했다 (접수번호 %s)"
                   % rcept_no, soft=True)
    tb = max(cand, key=len)
    out, act, ordn = [], None, 0
    for tr in re.findall(r"<TR\b.*?</TR>", tb, re.S | re.I):
        tes = re.findall(r"<TE\b.*?</TE>", tr, re.S | re.I)
        cells = [re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", c)).strip() for c in tes]
        if not cells:
            continue
        # ALEVEL 이 들여쓰기 깊이다. 0 활동, 1 소계, 2 이하 항목.
        am = re.search(r'ALEVEL="(\d+)"', tes[0])
        alevel = int(am.group(1)) if am else 2
        label = cells[0]
        if not label or re.match(r"^[\s\-]*$", label):
            continue
        nums = [to_num(c) for c in cells[1:]]
        half = max(1, len(nums) // 2)
        def first(seq):
            for v in seq:
                if v is not None:
                    return v
            return None
        cur, pri = first(nums[:half]), first(nums[half:])
        # 'I. 영업활동으로 인한 현금흐름' 처럼 로마숫자·번호가 붙는다.
        # 전각 로마숫자(Ⅰ~Ⅹ)를 쓰는 서식이 많아 같이 벗긴다.
        nm = re.sub(r"^[IVXivxⅠ-Ⅹ]+\s*[.．]?\s*|^\d+\s*[.．]\s*",
                    "", label).strip()
        n = norm_nm(nm)
        if re.search(TAIL_PAT, n):
            act = None
        for k, code in ACT.items():
            if k in n:
                act = code
                break
        ordn += 1
        out.append({"ord": ordn, "account_nm": nm, "account_detail": label,
                    "activity": act, "alevel": alevel,
                    "thstrm_nm": "당기", "thstrm": cur,
                    "frmtrm_nm": "전기", "frmtrm": pri})
    return tag_blocks(out)


# 영업활동 안의 네 블록. 일반기업회계기준 문단 2.65 의 간접법 구조 그대로다.
BLOCK_PAT = OrderedDict([
    # K-IFRS 공시가 흔히 쓰는 묶음 한 줄. 당기순이익 패턴보다 먼저 본다
    ("ADJ", r"^조정$|^조정항목|조정을?위한|손익조정|조정.{0,2}가감"),
    ("NI", r"당기순(이익|손익|손실)"),
    ("ADJ_ADD", r"유출이?없는.{0,6}비용|가산할.{0,4}항목|현금.{0,4}유출.{0,4}없는"),
    ("ADJ_SUB", r"유입이?없는.{0,6}수익|차감할.{0,4}항목|현금.{0,4}유입.{0,4}없는"),
    ("WC", r"자산.{0,2}부채의?변동|운전자본"),
])


def tag_blocks(lines):
    """영업활동 줄에 어느 블록(손익조정이냐 운전자본이냐)인지 붙인다.

    같은 '제품' 이라도 조정 블록에 있으면 손익, 자산부채변동 블록에 있으면
    운전자본이다. 당기 금액을 어디서 끌어올지가 여기서 갈린다.
    """
    blk = None
    for ln in lines:
        n = norm_nm(ln["account_nm"])
        if ln.get("activity") != "OP":
            blk = None
        else:
            for code, pat in BLOCK_PAT.items():
                if re.search(pat, n):
                    blk = code
                    break
        ln["block"] = blk
    return lines


# ────────────────────── 전기 양식에 당기 숫자를 끼워 넣기
# 블록별로 당기 배분의 어느 그룹에서 끌어올지
BLOCK_GROUPS = {
    "ADJ": ("EXP", "REV"),
    "NI": ("NI",),
    "ADJ_ADD": ("EXP",),
    "ADJ_SUB": ("REV",),
    "WC": ("WC", "DIR"),
}
ACT_GROUPS = {"INV": ("INV_OUT", "INV_IN"), "FIN": ("FIN_OUT", "FIN_IN")}

_MOTION = (r"(의)?\s*(순)?(증가|감소|증감|취득|처분|상환|차입|발행|수취|수령|지급|납부"
           r"|회수|대체|유입|유출|전입|환입)")


def core_name(label):
    """'매출채권의 감소 (증가)' -> '매출채권'. 계정 이름만 남긴다."""
    s = norm_nm(label)
    s = re.sub(r"\(.*?\)", "", s)
    s = re.sub(r"^[0-9]+[.．]", "", s)
    prev = None
    while prev != s:
        prev = s
        s = re.sub(_MOTION + r"$", "", s)
    return s.strip()


IN_WORDS = r"감소|처분|회수|유입|차입|발행|증자|수취|수령"
OUT_WORDS = r"증가|취득|상환|지급|유출|감자|배당|납부"


def direction(lines, i):
    """그 줄이 유입 쪽인지 유출 쪽인지.

    '투자활동으로 인한 현금유입액' 같은 머리글 아래에 있으면 그것이 가장 확실하다.
    없으면 항목 이름의 동사로 가른다. 투자활동은 자산이라 감소가 유입,
    재무활동은 부채·자본이라 증가가 유입이다.
    """
    for j in range(i, -1, -1):
        n = norm_nm(lines[j]["account_nm"])
        if re.search(r"현금유입액$", n):
            return "IN"
        if re.search(r"현금유출액$", n):
            return "OUT"
        if re.search(r"^(영업|투자|재무)활동", n) and j != i:
            break
    n = norm_nm(lines[i]["account_nm"])
    act = lines[i].get("activity")
    # '단기차입금의 상환' 은 '차입' 글자가 있어도 유출이다. 동작어(상환·지급·납부·감자)를 먼저 본다.
    # 다만 '상환전환우선주의 발행' 처럼 상품 이름에 든 '상환' 은 동작어가 아니라 지우고 본다
    nv = re.sub(r"상환(전환)?우선주|상환권", "우선주", n)
    if re.search(r"상환|지급|납부|감자", nv):
        return "OUT"
    if act == "FIN":
        if re.search(r"차입|발행|증자|유입", n):
            return "IN"
        if re.search(r"감소|유출", n):
            return "OUT"
    if re.search(IN_WORDS, n):
        return "IN"
    if re.search(OUT_WORDS, n):
        return "OUT"
    return None


def map_current(lines, work):
    """전기 표시항목마다 당기 금액을 찾는다.

    **정확 일치를 먼저 전부 소진하고, 그다음에만 포함관계를 본다.** 순서를 지키지
    않으면 '선급금' 이 '장기선급금' 을 먹고 '예수금' 이 '부가세예수금' 을 먹는다.
    확실하지 않으면 **비워 둔다.** 억지로 갖다 붙이면
    합계는 맞는데 줄이 틀린 현금흐름표가 나온다.
    """
    allocs = work.get("allocations") or []
    for x in allocs:
        x["_tag"] = norm_nm(x.get("tag") or "")
        x["_acc"] = norm_nm(x.get("account") or "")

    rows = []
    for i, ln in enumerate(lines):
        nm, n = ln["account_nm"], norm_nm(ln["account_nm"])
        act, blk, lv = ln.get("activity"), ln.get("block"), ln.get("alevel", 2)
        subtotal = (lv <= 1) or bool(re.search(TAIL_PAT, n)) or \
            bool(re.search(ACT_HEAD, n)) or bool(re.search(SUB_HEAD, n)) or \
            bool(re.search(GEN_SUB, n))
        if act == "OP":
            # 전기에 비용으로 낸 항목이 당기에 환입일 수 있다. 양쪽을 다 본다.
            groups = (("EXP", "REV") if blk in ("ADJ_ADD", "ADJ_SUB", "ADJ")
                      else BLOCK_GROUPS.get(blk))
        else:
            groups = ACT_GROUPS.get(act)
            d = direction(lines, i)
            if groups and d:
                groups = (groups[0],) if d == "OUT" else (groups[1],)
        rows.append({"line": nm, "norm": n, "core": core_name(nm),
                     "activity": act, "block": blk, "alevel": lv,
                     "subtotal": subtotal, "frmtrm": ln.get("frmtrm"),
                     "groups": groups or (), "amount": None,
                     "how": "소계" if subtotal else "미작성", "picks": []})

    # 영업활동 블록 머리(조정 가감·자산부채 변동 …) 아래에 세부 줄이 있으면 그 머리는 소계다.
    # 세부가 없으면 묶음 한 줄이라 그 줄에 블록 금액을 붙인다 (아래 1.5차)
    for i, r in enumerate(rows):
        blk = r["block"]
        if r["subtotal"] or r["activity"] != "OP" or blk not in BLOCK_PAT \
                or not re.search(BLOCK_PAT[blk], r["norm"]):
            continue
        r["block_head"] = True
        for q in rows[i + 1:]:
            if q["activity"] != "OP" or q["block"] != blk:
                break
            if q["subtotal"] or any(re.search(pt, q["norm"]) for pt in POLICY_PAT.values()):
                continue
            r["subtotal"], r["how"], r["has_detail"] = True, "소계", True
            break
    live = [r for r in rows if not r["subtotal"] and r["groups"]]
    cores = set(r["core"] for r in live if r["core"])
    used = set()

    def claim(r, pick, how):
        r["amount"] = sum(float(x["amount"]) for x in pick)
        r["how"] = how
        r["picks"] = sorted(set("%s/%s" % (x.get("account"), x.get("group"))
                                for x in pick))
        for x in pick:
            used.add(id(x))

    def cands(r):
        return [x for x in allocs
                if x.get("group") in r["groups"] and id(x) not in used]

    # 1차 정확 일치 — 태그 그다음 계정 이름
    for r in live:
        p = [x for x in cands(r) if x["_tag"] and x["_tag"] == r["norm"]]
        if p:
            claim(r, p, "태그 일치")
    for r in live:
        if r["amount"] is not None or not r["core"]:
            continue
        p = [x for x in cands(r) if x["_acc"] == r["core"]]
        if p:
            claim(r, p, "계정 일치")
    # 이자·배당·법인세 줄은 회사마다 이름이 다르다 (배당금의 수취 / 배당의 수취). 같은 정책 패턴끼리 맞춘다
    for r in live:
        if r["amount"] is not None:
            continue
        pat = next((pt for pt in POLICY_PAT.values() if re.search(pt, r["norm"])), None)
        if not pat:
            continue
        p = [x for x in cands(r) if x["_tag"] and re.search(pat, x["_tag"])]
        if p:
            claim(r, p, "정책 항목 일치")
    # 1.5차 묶음 한 줄 — 「당기순이익조정을 위한 가감」「자산·부채의 변동」처럼 블록 머리 한 줄에
    # 금액을 몰아 적고 세부가 없는 양식. 그 블록의 남은 배분을 전부 붙인다 (직접법 줄은 이미 위에서 가져갔다)
    head_groups = {"NI": ("NI",), "ADJ": ("EXP", "REV"), "ADJ_ADD": ("EXP",),
                   "ADJ_SUB": ("REV",), "WC": ("WC",)}
    for i, r in enumerate(rows):
        if r["subtotal"] or r["amount"] is not None or not r.get("block_head"):
            continue
        blk = r["block"]
        if blk not in head_groups:
            continue
        p = [x for x in allocs if x.get("group") in head_groups[blk] and id(x) not in used]
        if p:
            claim(r, p, "블록 합계 (세부 없는 묶음 한 줄)")
    # 2차 포함관계 — 다른 줄이 정확히 이름을 대고 있는 계정은 건드리지 않는다
    for r in live:
        if r["amount"] is not None:
            continue
        p = [x for x in cands(r)
             if x["_tag"] and len(x["_tag"]) >= 4 and
             (x["_tag"] in r["norm"] or r["norm"] in x["_tag"])]
        if p:
            claim(r, p, "태그 부분일치")
            continue
        c = r["core"]
        if len(c) < 3:
            continue
        p = [x for x in cands(r) if x["_acc"] and x["_acc"] not in cores and
             (c in x["_acc"] or x["_acc"] in c)]
        if p:
            claim(r, p, "이름 포함 — 확인 필요")

    leftover = OrderedDict()
    for x in allocs:
        if id(x) in used or x.get("group") in ("NC_DR", "NC_CR", "MERGE", "FX"):
            continue
        k = "%s | %s | %s" % (x.get("group"), x.get("tag") or "(태그없음)",
                              x.get("account"))
        leftover[k] = leftover.get(k, 0.0) + float(x["amount"])
    # 당기 배분이 하나도 남지 않았는데 빈 줄이 있으면 그 줄의 당기 금액은 0 이다 (예: 당기에 납부한
    # 법인세가 없다). 남은 배분이 있으면 그것이 그 줄 몫일 수 있으니 비워 둔다
    if not any(abs(v) > 0.5 for v in leftover.values()):
        for r in live:
            if r["amount"] is None:
                r["amount"], r["how"] = 0.0, "당기 해당 없음 (남은 배분이 없다)"
    return rows, leftover


# ────────────────────────────────────────────────── 당기와 대조
# 세 활동 블록 밖의 줄. 여기부터는 활동 구간이 끝난 것으로 본다.
TAIL_PAT = (r"현금(및?현금성자산)?의?(순)?(증감|증가|감소)|기초.{0,10}현금|기말.{0,10}현금"
            r"|환율변동효과|외화표시.{0,8}환산")
# 대조에서 '미작성' 으로 띄우지 않을 줄. 소계와 출발점이다.
SKIP_PAT = (r"^(영업활동|투자활동|재무활동).{0,6}현금흐름$|" + TAIL_PAT +
            r"|^당기순(이익|손익|손실)|법인세.{0,8}차감전|영업에서.{0,4}창출된"
            r"|^영업으로부터.{0,6}창출된")


def compare(lines, work):
    """전기 표시항목마다 당기 배분에 대응하는 태그가 있는지 본다.

    이름이 완전히 같지 않아도 되게 공백을 지우고 부분 일치까지 본다. 그래도
    못 찾은 것이 '당기에 아직 안 채운 자리' 다. 자동으로 채우지 않는다.
    사람이 보고 판단할 목록을 만들 뿐이다.
    """
    tags = set()
    for x in (work.get("allocations") or []):
        t = x.get("tag")
        if t:
            tags.add(norm_nm(t))
    ntags = list(tags)
    rows = []
    for ln in lines:
        nm = ln["account_nm"]
        n = norm_nm(nm)
        if not n:
            continue
        if re.search(SKIP_PAT, n):
            rows.append({"line": nm, "activity": ln["activity"],
                         "frmtrm": ln["frmtrm"], "state": "소계·합계"})
            continue
        hit = None
        if n in tags:
            hit = n
        else:
            for t in ntags:
                if len(t) >= 4 and (t in n or n in t):
                    hit = t
                    break
        rows.append({"line": nm, "activity": ln["activity"],
                     "frmtrm": ln["frmtrm"],
                     "state": "당기 매핑됨" if hit else "미작성",
                     "matched_tag": hit})
    extra = sorted(tags - set(r.get("matched_tag") for r in rows if r.get("matched_tag")))
    return rows, extra


# ──────────────────────────────────────────────────────────── 주석
def fetch_note_tables(key, rcept_no):
    """현금흐름 관련 주석의 제목과 표를 통째로 가져온다.

    '(단위: 천원)' 이 별도 표로 앞에 오는 서식이 많다. 제목 뒤 세 표까지 훑어
    행이 둘 이상인 것을 데이터 표로 본다.
    """
    text = unzip_or_fail(call("document.xml", key, rcept_no=rcept_no),
                         key, "공시 원문")
    parts = re.split(r"(<TABLE\b.*?</TABLE>)", text, flags=re.S | re.I)
    tabs = [i for i, p in enumerate(parts)
            if p.lstrip().upper().startswith("<TABLE")]

    def rows_of(tb):
        out = []
        for tr in re.findall(r"<TR\b.*?</TR>", tb, re.S | re.I):
            cs = [re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", c)).strip()
                  for c in re.findall(r"<T[EDH]\b.*?</T[EDH]>", tr, re.S | re.I)]
            if any(cs):
                out.append(cs)
        return out

    found = []
    for pos, i in enumerate(tabs):
        before = re.sub(r"\s+", " ",
                        re.sub(r"<[^>]+>", " ", parts[i - 1] if i else "")).strip()
        tail = before[-150:]
        label = None
        for lb, pat in NOTE_PAT.items():
            if lb == "현금흐름표":
                continue                       # 재무제표 본표는 여기서 제외
            if re.search(pat, re.sub(r"\s+", "", tail)):
                label = lb
                break
        if not label:
            continue
        for j in tabs[pos:pos + 3]:
            rs = rows_of(parts[j])
            if len(rs) >= 2:
                title = re.split(r"(?<=[.。])\s|다음과 같습니다", tail)[-2:]
                head = re.findall(r"\d+\s*[.．]\s*[^.]{2,40}", tail)
                found.append({"label": label,
                              "title": (head[-1].strip() if head else tail[-60:]),
                              "intro": tail[-140:], "rows": rs})
                break
    # 같은 표가 두 번 잡히지 않게
    seen, out = set(), []
    for f in found:
        k = (f["label"], len(f["rows"]), tuple(f["rows"][0])[:3])
        if k in seen:
            continue
        seen.add(k)
        out.append(f)
    return out


def fetch_notes(key, rcept_no):
    """공시 원문에서 현금흐름 관련 주석 제목을 찾는다.

    사업보고서 원문은 수십 MB 라 통째로 두지 않고 제목만 뽑는다. 당기에도
    같은 주석을 써야 하므로 '무엇을 써야 하는지' 목록으로만 쓴다.
    """
    raw = call("document.xml", key, rcept_no=rcept_no)
    text = re.sub(r"<[^>]+>", "\n", unzip_or_fail(raw, key, "공시 원문"))
    found = OrderedDict()
    for line in text.split("\n"):
        s = line.strip()
        if not (4 <= len(s) <= 60):
            continue
        for label, pat in NOTE_PAT.items():
            if re.search(pat, re.sub(r"\s+", "", s)):
                found.setdefault(label, [])
                if s not in found[label] and len(found[label]) < 6:
                    found[label].append(s)
    return found


# ──────────────────────────────── 공시CF·주석 (전기 양식) 시트
def _styler(ws):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    thin = Side(style="thin", color="BFBFBF")
    BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

    def put(r, c, v, bold=False, fill=None, num=False, wrap=False, indent=0):
        cell = ws.cell(row=r, column=c, value=v)
        cell.font = Font(name=FONT_NAME, size=FONT_SIZE, bold=bold)
        cell.border = BOX
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)
        if num:
            cell.number_format = NUMFMT
        cell.alignment = Alignment(vertical="center", wrap_text=wrap,
                                   indent=indent)
        return cell
    return put


HEAD, WARN, OKF, INFO, KEYIN = "D9E1F2", "FFC7CE", "E2EFDA", "FFF2CC", "FFF9C4"


def write_disclosure_sheet(path, meta, rows, leftover, work):
    """전기 공시 양식 그대로 줄을 깔고 당기 금액을 끼워 넣는다."""
    from openpyxl import load_workbook, Workbook
    NAME = "공시CF_전기양식"
    wb = load_workbook(path) if os.path.exists(path) else Workbook()
    if not os.path.exists(path):
        wb.remove(wb.active)
    if NAME in wb.sheetnames:
        del wb[NAME]
    ws = wb.create_sheet(NAME, 0)
    put = _styler(ws)
    r = 1
    put(r, 1, "현금흐름표 (전기 공시 양식)", bold=True, fill=HEAD)
    for c in range(2, 7):
        put(r, c, None, fill=HEAD)
    r += 1
    put(r, 1, "%s   전기 양식 출처: %s %s %s"
        % (meta.get("회사", ""), meta.get("사업연도", ""),
           meta.get("보고서", ""), meta.get("접수번호", "")))
    r += 1
    put(r, 1, "당기 금액은 cf_work.json 배분에서 끌어왔다. 빨강은 회계사가 채운다")
    r += 2
    for i, h in enumerate(("과 목", "당기", "전기(공시)", "연결 방법",
                           "끌어온 배분"), start=1):
        put(r, i, h, bold=True, fill=HEAD)
    r += 1
    miss = 0
    first_line = r
    cash_pri = sum(float(x.get("pri") or 0) for x in (work.get("accounts") or []) if x.get("is_cash"))
    cash_cur = sum(float(x.get("cur") or 0) for x in (work.get("accounts") or []) if x.get("is_cash"))
    fx_sum = sum(float(x["amount"]) for x in (work.get("allocations") or []) if x.get("group") == "FX")
    for row in rows:
        lv = row["alevel"]
        put(r, 1, row["line"], bold=(lv <= 1), indent=min(lv, 3),
            fill=(HEAD if lv == 0 else None))
        if row["subtotal"]:
            put(r, 2, None, num=True, fill=(HEAD if lv == 0 else INFO))
            put(r, 3, row["frmtrm"], num=True)
            put(r, 4, "소계 — 합계는 회계사가 건다")
            put(r, 5, None)
        else:
            got = row["amount"] is not None
            put(r, 2, row["amount"], num=True, fill=(None if got else KEYIN))
            put(r, 3, row["frmtrm"], num=True)
            put(r, 4, row["how"],
                fill=(WARN if not got else
                      (INFO if "확인 필요" in row["how"] else OKF)))
            put(r, 5, ", ".join(row["picks"]))
            if not got:
                miss += 1
        r += 1
    _fill_totals(ws, put, rows, first_line, cash_pri, cash_cur, fx_sum)
    r += 1
    put(r, 1, "전기 양식에 자리가 없는 당기 배분 — 어느 줄에 넣을지 정한다",
        bold=True, fill=INFO)
    for c in range(2, 6):
        put(r, c, None, fill=INFO)
    r += 1
    for k, v in leftover.items():
        put(r, 1, k)
        put(r, 2, v, num=True, fill=KEYIN)
        put(r, 3, None)
        put(r, 4, "전기에 없던 표시항목")
        put(r, 5, None)
        r += 1
    r += 1
    tot = OrderedDict([("영업", 0.0), ("투자", 0.0), ("재무", 0.0)])
    for x in (work.get("allocations") or []):
        g = x.get("group")
        if g in ("NI", "EXP", "REV", "WC", "DIR"):
            tot["영업"] += float(x["amount"])
        elif g in ("INV_OUT", "INV_IN"):
            tot["투자"] += float(x["amount"])
        elif g in ("FIN_OUT", "FIN_IN"):
            tot["재무"] += float(x["amount"])
    put(r, 1, "정산표 기준 활동별 합계 (이 시트를 다 채우면 여기에 맞아야 한다)",
        bold=True, fill=HEAD)
    for c in range(2, 6):
        put(r, c, None, fill=HEAD)
    r += 1
    for k, v in tot.items():
        put(r, 1, "%s활동 현금흐름" % k)
        put(r, 2, v, num=True)
        put(r, 3, None)
        put(r, 4, "cf_work.json")
        put(r, 5, None)
        r += 1
    for w_, col in ((52, "A"), (18, "B"), (18, "C"), (20, "D"), (40, "E")):
        ws.column_dimensions[col].width = w_
    ws.freeze_panes = "A6"
    wb.save(path)
    _scrub_props(path)
    return miss


def _fill_totals(ws, put, rows, first_line, cash_pri, cash_cur, fx_sum):
    """소계 칸에 합계 수식을 건다. 기계적인 합만 하고 판단은 하지 않는다.

    활동 머리 = 그 활동의 맨 위 항목 합(현금유입액·유출액 소머리가 있으면 소머리 합, 세부가 있는
    블록 머리는 그 머리), 소머리·블록 머리 = 그 아래 세부 합, 환율변동효과 = FX 배분,
    순증감 = 세 활동 + 환율, 기초·기말 현금 = 정산표 현금 계정. 「영업에서 창출된 현금」 같은
    중간 소계는 더하지 않는다. 양식이 다르면 사람이 고친다
    """
    n = len(rows)
    X = lambda k: first_line + k                       # noqa: E731
    is_pol = lambda r: any(re.search(pt, r["norm"]) for pt in POLICY_PAT.values())  # noqa: E731

    def sumf(cells):
        return "=" + "+".join("B%d" % X(k) for k in cells)

    def setf(k, cells, how):
        if cells:
            ws.cell(row=X(k), column=2, value=sumf(cells))
            ws.cell(row=X(k), column=4, value=how)

    outer = [k for k, r in enumerate(rows) if re.search(ACT_HEAD, r["norm"]) and r["subtotal"]]
    heads, fx_row, net_row = [], None, None
    for i in outer:
        j = i + 1
        while j < n and j not in outer and not re.search(TAIL_PAT, rows[j]["norm"]):
            j += 1
        subs = [k for k in range(i + 1, j) if re.search(SUB_HEAD, rows[k]["norm"])]
        top = []
        if subs:
            top += [k for k in range(i + 1, subs[0]) if not rows[k]["subtotal"]]
            for si, k in enumerate(subs):
                e = subs[si + 1] if si + 1 < len(subs) else j
                setf(k, [q for q in range(k + 1, e) if not rows[q]["subtotal"]], "소계 — 아래 명세 줄의 합 (수식)")
                top.append(k)
        else:
            k = i + 1
            while k < j:
                r = rows[k]
                if r.get("has_detail"):
                    e = k + 1
                    while e < j and rows[e]["block"] == r["block"] and not rows[e].get("block_head") \
                            and not is_pol(rows[e]):
                        e += 1
                    setf(k, [q for q in range(k + 1, e) if not rows[q]["subtotal"]],
                         "소계 — 아래 명세 줄의 합 (수식)")
                    top.append(k)
                    k = e
                    continue
                if not r["subtotal"]:
                    top.append(k)
                k += 1
        setf(i, top, "소계 — 아래 항목의 합 (수식)")
        heads.append(X(i))
    for k, row in enumerate(rows):
        nn = row["norm"]
        if re.search(r"환율변동효과|외화표시.{0,8}환산", nn):
            fx_row = X(k)
            ws.cell(row=X(k), column=2, value=fx_sum)
            ws.cell(row=X(k), column=4, value="FX 배분 합계")
        elif re.search(r"현금(및?현금성자산)?의?(순)?(증감|증가|감소)", nn):
            net_row = X(k)
        elif re.search(r"^기초.{0,10}현금", nn):
            ws.cell(row=X(k), column=2, value=cash_pri)
            ws.cell(row=X(k), column=4, value="정산표 현금 계정 전기말")
        elif re.search(r"^기말.{0,10}현금", nn):
            ws.cell(row=X(k), column=2, value=cash_cur)
            ws.cell(row=X(k), column=4, value="정산표 현금 계정 당기말")
    if net_row and heads:
        ws.cell(row=net_row, column=2,
                value="=" + "+".join("B%d" % x for x in heads + ([fx_row] if fx_row else [])))
        ws.cell(row=net_row, column=4, value="세 활동 + 환율 (수식)")
    for row_ in ws.iter_rows(min_row=first_line, max_row=first_line + n, min_col=2, max_col=3):
        for c in row_:
            c.number_format = NUMFMT


def lines_from_sheet(path, sheet, col_label=None, col_amount=None):
    """보관한 전기 재무제표 엑셀의 현금흐름표 시트를 DART 와 같은 줄 목록으로 읽는다.

    머리글 행(「과목」)을 찾고, 금액은 그 오른쪽 첫 숫자 열이다. 이 금액이 당기 재무제표에서는
    전기(비교) 금액이다. 인증키 없이 전기 양식을 쓸 때의 경로다
    """
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    if sheet not in wb.sheetnames:
        raise Fail("전기 공시 파일에 '%s' 시트가 없다. 있는 시트: %s" % (sheet, ", ".join(wb.sheetnames)))
    ws = wb[sheet]
    hr = None
    for r in range(1, min(ws.max_row, 30) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and v.replace(" ", "") in ("과목", "계정과목"):
                hr, col_label = r, col_label or c
                break
        if hr:
            break
    if not hr:
        raise Fail("'%s' 시트에서 머리글(과목)을 못 찾았다" % sheet)
    if not col_amount:
        # 주석 열(숫자 주석 번호일 수 있다)은 건너뛴다. 기간이 적힌 머리 열을 먼저 고른다
        heads = {c: str(ws.cell(row=hr, column=c).value or "").replace(" ", "")
                 for c in range(col_label + 1, ws.max_column + 1)}
        cand = [c for c, h in heads.items() if "주석" not in h and any(
            isinstance(ws.cell(row=r, column=c).value, (int, float)) for r in range(hr + 1, ws.max_row + 1))]
        dated = [c for c in cand if re.search(r"20\d\d|제\d+기|당기|전기|반기|분기|금액", heads[c])]
        col_amount = (dated or cand or [None])[0]
        if not col_amount:
            raise Fail("'%s' 시트에서 금액 열을 못 찾았다" % sheet)
    out, act = [], None
    for r in range(hr + 1, ws.max_row + 1):
        label = ws.cell(row=r, column=col_label).value
        if not isinstance(label, str) or not label.strip():
            continue
        nm = re.sub(r"^[IVXivxⅠ-Ⅹ]+\s*[.．]?\s*|^\d+\s*[.．]\s*", "", label.strip())
        n = norm_nm(nm)
        if re.search(TAIL_PAT, n):
            act = None
        head = bool(re.search(ACT_HEAD, n))
        for k, code in ACT.items():
            if n.startswith(k):
                act = code
                break
        out.append({"ord": r, "account_nm": nm, "account_detail": label,
                    "activity": act, "alevel": 0 if head else 2,
                    "thstrm_nm": "", "thstrm": None, "frmtrm_nm": "전기",
                    "frmtrm": to_num(ws.cell(row=r, column=col_amount).value)})
    return tag_blocks(out)


def notes_from_sheet(path, sheet):
    """전기 주석 시트에서 「(n) 제목」 아래 표를 읽어 write_notes_sheet 가 받는 꼴로 만든다."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    if sheet not in wb.sheetnames:
        raise Fail("전기 공시 파일에 '%s' 시트가 없다" % sheet)
    ws = wb[sheet]
    tables, cur = [], None
    for r in range(1, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        first = vals[0] if vals else None
        if isinstance(first, str) and re.match(r"^\(\d+\)", first.strip()):
            title = re.sub(r"^\(\d+\)\s*", "", first.strip())
            lab = ("비현금거래" if re.search(r"유출이 없는|유입과 유출이 없는|비현금", title) else
                   "재무활동 부채" if "재무활동" in title and "부채" in title else
                   "영업창출현금" if "영업에서" in title else title)
            cur = {"label": lab, "title": title, "intro": "", "rows": []}
            tables.append(cur)
            continue
        if cur is None:
            continue
        cells = [v for v in vals]
        while cells and cells[-1] is None:
            cells.pop()
        if not cells:
            continue
        if isinstance(first, str) and first.strip().startswith("주)"):
            cur["intro"] = (cur["intro"] + " " + first.strip()).strip()
            continue
        cur["rows"].append(["" if v is None else v for v in cells])
    return [t for t in tables if t["rows"]]


def offline_prior(prior_file, sheet, notes_sheet, work_path, out_xlsx):
    """--prior-file 경로. DART 대신 보관한 전기 공시 엑셀로 전기양식 시트 둘을 만든다."""
    work = json.load(io.open(work_path, encoding="utf-8"))
    lines = lines_from_sheet(prior_file, sheet)
    meta = {"회사": (work.get("meta") or {}).get("entity", ""),
            "사업연도": "", "보고서": os.path.basename(prior_file), "접수번호": sheet}
    rows, leftover = map_current(lines, work)
    miss = write_disclosure_sheet(out_xlsx, meta, rows, leftover, work)
    W("    '공시CF_전기양식': %d줄, 당기 미작성 %d개, 자리 없는 배분 %d건 (출처 %s!%s)\n"
      % (len(rows), miss, len(leftover), os.path.basename(prior_file), sheet))
    for row in rows:
        if not row["subtotal"] and row["amount"] is None:
            W("      미작성: %s (전기 %s)\n" % (row["line"], "{:,.0f}".format(row["frmtrm"] or 0)))
    n = 0
    if notes_sheet:
        tabs = notes_from_sheet(prior_file, notes_sheet)
        n = write_notes_sheet(out_xlsx, dict(meta, 접수번호=notes_sheet), tabs, work)
        W("    'CF주석_전기양식': 주석 표 %d개 (출처 %s!%s)\n" % (n, os.path.basename(prior_file), notes_sheet))
    return miss


def write_notes_sheet(path, meta, tables, work):
    """전기 주석 표를 그대로 옮기고 당기 칸을 비워 둔다.

    전기 감사보고서의 '당기' 열이 당기 재무제표에서는 '전기' 비교란이 된다.
    그래서 원문을 그대로 두고 당기 열만 새로 붙인다. 숫자를 만들지 않는다.
    """
    from openpyxl import load_workbook, Workbook
    NAME = "CF주석_전기양식"
    wb = load_workbook(path) if os.path.exists(path) else Workbook()
    if not os.path.exists(path):
        wb.remove(wb.active)
    if NAME in wb.sheetnames:
        del wb[NAME]
    ws = wb.create_sheet(NAME, 1)
    put = _styler(ws)
    r = 1
    put(r, 1, "현금흐름 관련 주석 (전기 공시 양식)", bold=True, fill=HEAD)
    for c in range(2, 8):
        put(r, c, None, fill=HEAD)
    r += 1
    put(r, 1, "%s   출처: %s %s %s"
        % (meta.get("회사", ""), meta.get("사업연도", ""),
           meta.get("보고서", ""), meta.get("접수번호", "")))
    r += 1
    put(r, 1, "아래는 전기 주석 원문이다. 전기의 '당기' 열이 당기 재무제표의 "
              "'전기' 비교란이 된다. 노란 칸을 채운다")
    r += 2
    if not tables:
        put(r, 1, "현금흐름 관련 주석 표를 찾지 못했다. --notes 로 다시 받는다",
            fill=WARN)
        wb.save(path)
        _scrub_props(path)
        return 0
    nc = OrderedDict()
    for x in (work.get("allocations") or []):
        if x.get("group") == "NC_CR":
            t = x.get("tag") or "(태그없음)"
            nc[t] = nc.get(t, 0.0) + float(x["amount"])
    for t in tables:
        put(r, 1, "[%s]  %s" % (t["label"], t["title"]), bold=True, fill=HEAD)
        for c in range(2, 8):
            put(r, c, None, fill=HEAD)
        r += 1
        put(r, 1, t["intro"], wrap=True)
        r += 1
        width = max(len(x) for x in t["rows"])
        for i, cs in enumerate(t["rows"]):
            for c in range(width):
                v = cs[c] if c < len(cs) else None
                n = to_num(v) if c else None
                put(r, c + 1, (n if n is not None else v), bold=(i == 0),
                    num=(n is not None), fill=(HEAD if i == 0 else None))
            put(r, width + 1, "당기" if i == 0 else None, bold=(i == 0),
                fill=(HEAD if i == 0 else KEYIN))
            r += 1
        if t["label"] == "비현금거래" and nc:
            r += 1
            put(r, 1, "당기 정산표의 비현금거래 (참고. 유의성은 회계사가 판단)",
                bold=True, fill=INFO)
            r += 1
            for k, v in nc.items():
                put(r, 1, k)
                put(r, 2, v, num=True)
                r += 1
        r += 2
    for w_, col in ((34, "A"), (22, "B"), (20, "C"), (16, "D"), (16, "E"),
                    (16, "F"), (16, "G")):
        ws.column_dimensions[col].width = w_
    wb.save(path)
    _scrub_props(path)
    return len(tables)


# ──────────────────────────────────────────────────────────── 엑셀
def write_sheet(path, meta, lines, pol, where, net, cmp_rows, extra, notes):
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    NAME = "전기공시CF"
    if os.path.exists(path):
        wb = load_workbook(path)
        if NAME in wb.sheetnames:
            del wb[NAME]
    else:
        wb = Workbook()
        wb.remove(wb.active)
    ws = wb.create_sheet(NAME, 0)

    thin = Side(style="thin", color="BFBFBF")
    BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
    HEAD = PatternFill("solid", fgColor="D9E1F2")
    WARN = PatternFill("solid", fgColor="FFC7CE")
    OKF = PatternFill("solid", fgColor="E2EFDA")
    INFO = PatternFill("solid", fgColor="FFF2CC")

    r = 1

    def put(row, col, v, bold=False, fill=None, num=False, wrap=False):
        c = ws.cell(row=row, column=col, value=v)
        c.font = Font(name="맑은 고딕", size=9, bold=bold)
        c.border = BOX
        if fill:
            c.fill = fill
        if num:
            c.number_format = "#,##0;(#,##0);-"
        c.alignment = Alignment(vertical="center", wrap_text=wrap)
        return c

    put(r, 1, "전기 공시 현금흐름표에서 읽어온 것 (DART)", bold=True, fill=HEAD)
    for i in range(2, 7):
        put(r, i, None, fill=HEAD)
    r += 1
    for k, v in meta.items():
        put(r, 1, k)
        put(r, 2, v)
        r += 1
    r += 1

    put(r, 1, "회계정책 (제1007호 문단 31 — 매 기간 일관성)", bold=True, fill=HEAD)
    for i in range(2, 7):
        put(r, i, None, fill=HEAD)
    r += 1
    put(r, 1, "항목", bold=True)
    put(r, 2, "전기 활동", bold=True)
    put(r, 3, "전기 표시항목 이름", bold=True)
    r += 1
    for k in POLICY_PAT:
        put(r, 1, k)
        if k in pol:
            put(r, 2, pol[k], fill=OKF)
            put(r, 3, where.get(k, ""))
        else:
            put(r, 2, "전기 표시 없음", fill=INFO)
            put(r, 3, "회계사가 판단해 inputs 에 넣는다")
        r += 1
    put(r, 1, "순액 표시 의심")
    put(r, 2, ", ".join(net) if net else "없음", fill=(INFO if net else None))
    r += 2

    put(r, 1, "표시항목별 대조 — 당기에 채워야 할 자리", bold=True, fill=HEAD)
    for i in range(2, 7):
        put(r, i, None, fill=HEAD)
    r += 1
    for i, h in enumerate(("전기 표시항목", "활동", "전기 금액",
                           "당기 상태", "대응한 태그"), start=1):
        put(r, i, h, bold=True)
    r += 1
    miss = 0
    for row in cmp_rows:
        put(r, 1, row["line"])
        put(r, 2, KOR.get(row["activity"], ""))
        put(r, 3, row["frmtrm"], num=True)
        f = None
        if row["state"] == "미작성":
            f, miss = WARN, miss + 1
        elif row["state"] == "당기 매핑됨":
            f = OKF
        put(r, 4, row["state"], fill=f)
        put(r, 5, row.get("matched_tag") or "")
        r += 1
    r += 1

    if extra:
        put(r, 1, "당기에만 있는 표시항목 (전기 공시에 없다. 신규 사유를 적는다)",
            bold=True, fill=INFO)
        r += 1
        for t in extra:
            put(r, 1, t)
            r += 1
        r += 1

    put(r, 1, "현금흐름 관련 주석 — 전기에 쓴 것. 당기에도 쓴다", bold=True, fill=HEAD)
    for i in range(2, 7):
        put(r, i, None, fill=HEAD)
    r += 1
    if notes:
        for label, titles in notes.items():
            put(r, 1, label, bold=True)
            put(r, 2, " / ".join(titles), wrap=True)
            r += 1
    else:
        put(r, 1, "주석은 --notes 로 받는다. 안 받았거나 원문에서 못 찾았다", fill=INFO)
        r += 1

    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 26
    ws.freeze_panes = "A2"
    wb.save(path)
    _scrub_props(path)
    return miss


# ─────────────────────────────────────────────────── 선입력에 옮기기
def fill_inputs(path, pol, net, meta, gaap, force):
    """cf_work.json 의 inputs.회계정책 을 전기 공시로 채운다.

    **회계정책만 채운다.** 활동 혼합 계정의 성격별 잔액은 계정별잔액명세서를 봐야
    나오므로 사람이 넣는다. 이미 적힌 값은 덮어쓰지 않는다(--force 제외).
    근거에 접수번호를 남겨 어느 공시에서 왔는지 되짚을 수 있게 한다.
    """
    with io.open(path, encoding="utf-8") as f:
        work = json.load(f)
    inp = work.setdefault("inputs", {})
    cur = inp.setdefault("회계정책", {})
    if gaap:
        cur.setdefault("기준", gaap) if not force else cur.update({"기준": gaap})
    n = 0
    for k, v in pol.items():
        if cur.get(k) and not force:
            continue
        cur[k] = v
        n += 1
    if net and (force or not cur.get("순액표시항목")):
        cur["순액표시항목"] = net
        n += 1
    src = ("DART 전기 공시 현금흐름표. %s %s %s (%s재무제표, 접수번호 %s). "
           "제1007호 문단 31 은 매 기간 일관성을 요구한다"
           % (meta.get("회사", ""), meta.get("사업연도", ""),
              meta.get("보고서", ""), meta.get("재무제표", ""),
              meta.get("접수번호", "")))
    if force or not cur.get("근거"):
        cur["근거"] = src
        n += 1
    inp.setdefault("활동혼합계정", [])
    inp.setdefault("미확인", [])
    note = "활동 혼합 계정의 성격별 잔액은 계정별잔액명세서를 받아 넣어야 한다"
    if not inp["활동혼합계정"] and note not in inp["미확인"]:
        inp["미확인"].append(note)
    with io.open(path, "w", encoding="utf-8") as f:
        json.dump(work, f, ensure_ascii=False, indent=1)
    return n


# ──────────────────────────────────────────────────────────── main
def main():
    ap = argparse.ArgumentParser(description="전기 공시 현금흐름표를 DART 에서 받는다")
    ap.add_argument("--key", help="DART 인증키를 직접 준다. 셸 기록에 남으니 권하지 않는다")
    ap.add_argument("--key-file", help="인증키가 첫 줄에 든 파일 경로")
    ap.add_argument("--set-key", action="store_true",
                    help="이용자 본인 인증키를 홈 폴더에 등록한다 (최초 1회)")
    ap.add_argument("--rcept", help="접수번호를 직접 준다. 주면 감사보고서 원문에서 읽는다")
    ap.add_argument("--find", help="회사 이름으로 고유번호만 찾는다")
    ap.add_argument("--corp", help="회사 이름")
    ap.add_argument("--corp-code", help="DART 고유번호 8자리")
    ap.add_argument("--year", help="사업연도 (전기)")
    ap.add_argument("--reprt", default="11011", choices=list(REPRT),
                    help="11011 사업 / 11012 반기 / 11013 1분기 / 11014 3분기")
    ap.add_argument("--fs", default="OFS", choices=["OFS", "CFS"],
                    help="OFS 재무제표(별도) / CFS 연결재무제표")
    ap.add_argument("--work", help="당기 cf_work.json. 주면 대조한다")
    ap.add_argument("--out-json", help="결과 JSON 경로")
    ap.add_argument("--out-xlsx", help="'전기공시CF' 시트를 넣을 엑셀 경로")
    ap.add_argument("--notes", action="store_true", help="공시 원문에서 주석 제목도 찾는다")
    ap.add_argument("--fill-inputs", metavar="CF_WORK",
                    help="cf_work.json 의 inputs.회계정책 을 전기 공시로 채운다. "
                         "활동 혼합 계정은 건드리지 않는다 (명세서를 봐야 하므로)")
    ap.add_argument("--gaap", choices=["kifrs", "kgaap"],
                    help="--fill-inputs 로 새로 만들 때의 기준")
    ap.add_argument("--force", action="store_true",
                    help="--fill-inputs 에서 이미 적힌 값도 덮어쓴다")
    ap.add_argument("--refresh-index", action="store_true", help="고유번호 캐시를 다시 받는다")
    a = ap.parse_args()

    if a.set_key:
        return setup_key()

    key, src = find_key(a.key, a.key_file)
    if not key:
        sys.stdout.write(no_key_message())
        return 2
    sys.stdout.write("인증키 출처: %s\n" % src)

    if a.find:
        hits = find_corp(key, a.find)
        if not hits:
            sys.stdout.write("'%s' 로 찾은 회사가 없다\n" % a.find)
            return 1
        sys.stdout.write("찾은 회사 %d곳 (위에서부터 유력)\n" % len(hits))
        for c in hits[:20]:
            sys.stdout.write("  %s  %-28s %s\n"
                             % (c["corp_code"], c["corp_name"][:28],
                                c["stock_code"] or "비상장"))
        return 0

    code = a.corp_code
    if not code:
        if not a.corp:
            sys.stdout.write("--corp 또는 --corp-code 가 필요하다\n")
            return 2
        hits = find_corp(key, a.corp)
        if not hits:
            sys.stdout.write("'%s' 로 찾은 회사가 없다. --find 로 확인한다\n" % a.corp)
            return 1
        code = hits[0]["corp_code"]
        sys.stdout.write("회사: %s (%s)%s\n"
                         % (hits[0]["corp_name"], code,
                            "" if len(hits) == 1
                            else "  ※ 동명 %d곳. --find 로 확인할 것" % len(hits)))
    if not a.year:
        sys.stdout.write("--year 가 필요하다 (전기 사업연도)\n")
        return 2

    rows, lines, rcept, via = [], [], a.rcept, "정형 재무제표 API"
    if not rcept:
        try:
            doc = call_json("fnlttSinglAcntAll.json", key, corp_code=code,
                            bsns_year=a.year, reprt_code=a.reprt, fs_div=a.fs)
            rows = doc.get("list") or []
            lines = extract_cf(rows)
            rcept = rows[0].get("rcept_no") if rows else None
        except Fail as e:
            if not getattr(e, "soft", False):
                raise
            sys.stdout.write("%s\n" % e)
    if not lines:
        # 비상장 외부감사 대상은 정형 API 에 없다. 감사보고서 원문으로 간다.
        sys.stdout.write("정형 재무제표에 없다. 감사보고서 원문을 찾는다\n")
        if not rcept:
            it = find_audit_report(key, code, a.year, consolidated=(a.fs == "CFS"))
            if not it:
                sys.stdout.write("%s년 %s를 못 찾았다\n"
                                 % (a.year, "연결감사보고서" if a.fs == "CFS"
                                    else "감사보고서"))
                return 1
            rcept = it["rcept_no"]
            sys.stdout.write("  %s  %s  접수 %s\n"
                             % (it.get("rcept_dt"), it.get("report_nm"), rcept))
        lines = cf_from_document(key, rcept)
        via = "감사보고서 원문"
    if not lines:
        sys.stdout.write("현금흐름표를 찾지 못했다. fs_div 를 %s 로 바꿔 본다\n"
                         % ("CFS" if a.fs == "OFS" else "OFS"))
        return 1
    sys.stdout.write("출처: %s\n" % via)

    pol, where, net = infer_policy(lines)
    sys.stdout.write("\n현금흐름표 표시항목 %d줄\n" % len(lines))
    sys.stdout.write("전기 회계정책 (제1007호 문단 31)\n")
    for k in POLICY_PAT:
        sys.stdout.write("  %-12s %s\n"
                         % (k, pol.get(k, "전기 표시 없음 — 회계사 판단")))
    if net:
        sys.stdout.write("  순액 표시 의심: %s\n" % ", ".join(net))

    cmp_rows, extra, work = [], [], {}
    if a.work:
        with io.open(a.work, encoding="utf-8") as f:
            work = json.load(f)
        cmp_rows, extra = compare(lines, work)
        miss = [r for r in cmp_rows if r["state"] == "미작성"]
        sys.stdout.write("\n당기 대조: 전기 표시항목 %d개 중 미작성 %d개\n"
                         % (len([r for r in cmp_rows if r["state"] != "소계·합계"]),
                            len(miss)))
        for m in miss:
            sys.stdout.write("  [%s] %s   전기 %s\n"
                             % (KOR.get(m["activity"], "?"), m["line"],
                                "{:,.0f}".format(m["frmtrm"]) if m["frmtrm"] is not None
                                else "-"))
        if extra:
            sys.stdout.write("  당기에만 있는 항목: %s\n" % ", ".join(extra))
    else:
        cmp_rows = [{"line": ln["account_nm"], "activity": ln["activity"],
                     "frmtrm": ln["frmtrm"], "state": "당기 미대조"}
                    for ln in lines]

    notes = OrderedDict()
    if a.notes:
        if rcept:
            sys.stdout.write("\n공시 원문에서 주석 제목을 찾는다 (rcept %s)\n" % rcept)
            notes = fetch_notes(key, rcept)
            for label, titles in notes.items():
                sys.stdout.write("  %-18s %s\n" % (label, " / ".join(titles)[:70]))
            if not notes:
                sys.stdout.write("  현금흐름 관련 주석 제목을 못 찾았다\n")

    name = a.corp
    if not name:
        try:
            name = next((c["corp_name"] for c in corp_index(key)
                         if c["corp_code"] == code), code)
        except Fail:
            name = code
    meta = OrderedDict([
        ("회사", name), ("고유번호", code), ("사업연도", a.year),
        ("보고서", REPRT.get(a.reprt, a.reprt)),
        ("재무제표", "연결" if a.fs == "CFS" else "별도"),
        ("접수번호", rcept or ""), ("출처", via),
        ("통화", (rows[0].get("currency") if rows else "KRW")),
    ])

    if a.out_json:
        out = {"meta": meta, "policy": pol, "policy_where": where,
               "net_presented": net, "cf_lines": lines,
               "compare": cmp_rows, "current_only_tags": extra,
               "notes": notes}
        with io.open(a.out_json, "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False, indent=1)
        sys.stdout.write("\nJSON: %s\n" % a.out_json)

    if a.out_xlsx:
        miss = write_sheet(a.out_xlsx, meta, lines, pol, where, net,
                           cmp_rows, extra, notes)
        sys.stdout.write("\n엑셀 시트 '전기공시CF': 미작성 %d개 빨강\n" % miss)
        if work:
            mrows, leftover = map_current(lines, work)
            m2 = write_disclosure_sheet(a.out_xlsx, meta, mrows, leftover, work)
            sys.stdout.write("엑셀 시트 '공시CF_전기양식': %d줄, 당기 미작성 %d개, "
                             "자리 없는 배분 %d건\n"
                             % (len([x for x in mrows if not x["subtotal"]]),
                                m2, len(leftover)))
        else:
            sys.stdout.write("'공시CF_전기양식' 은 --work 를 줘야 만든다\n")
        if a.notes:
            tabs = fetch_note_tables(key, rcept) if rcept else []
            n2 = write_notes_sheet(a.out_xlsx, meta, tabs, work)
            sys.stdout.write("엑셀 시트 'CF주석_전기양식': 주석 표 %d개\n" % n2)
        sys.stdout.write("파일: %s\n" % a.out_xlsx)

    if a.fill_inputs:
        n = fill_inputs(a.fill_inputs, pol, net, meta, a.gaap, a.force)
        sys.stdout.write("\ninputs.회계정책 %d개 항목을 채웠다: %s\n"
                         % (n, a.fill_inputs))
        sys.stdout.write("활동 혼합 계정(미수금·미지급금 등)은 건드리지 않았다. "
                         "계정별잔액명세서를 보고 사람이 넣는다\n")
    else:
        sys.stdout.write(
            "\n이 결과를 inputs.회계정책 에 옮긴다. --fill-inputs 로 자동으로 넣을 수 있다.\n")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Fail as e:
        sys.stdout.write("%s\n" % e)
        sys.exit(1 if getattr(e, "soft", False) else 2)
