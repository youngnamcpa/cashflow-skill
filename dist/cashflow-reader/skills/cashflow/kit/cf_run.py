# -*- coding: utf-8 -*-
"""현금흐름표 작성 한 번에 — 정산표에서 엑셀까지.

이 폴더 하나만 있으면 돈다. 설치할 것은 openpyxl 뿐이다.

    pip install openpyxl

순서를 강제한다. 산술이 닫히기 전에는 엑셀을 만들지 않는다. 순서를 바꾸면
틀린 현금흐름표가 완성된 것처럼 보인다.

    [0] 작성 기준을 정한다.  --basis > inputs.회계정책.기준 > cf_map meta.basis > meta.gaap
        kifrs      K-IFRS 종전 기준 (제1001호·개정 전 제1007호, 2026년 결산까지)
        kifrs1118  K-IFRS 제1118호 (개정 제1007호, 2027.1.1 이후 시작 회계연도. 조기 적용 가능)
        kgaap      일반기업회계기준
        셋 다 없으면 멈추고 --basis 를 달라고 한다. 스킬은 실행할 때 기준을 묻는다
    [1] 정산표를 읽어 계정별 잔액 증감을 뽑는다
    [2] 근거 배분(--alloc)을 넣고 엔진을 돌려 나머지를 자동 배분한다
    [3] cf_work.json 을 쓴다 (meta.basis 에 작성 기준을 남긴다)
    [4] cf_verify.py 로 검증한다.  통과 못 하면 여기서 멈춘다
    [5] 엑셀 3시트를 만든다 (공시CF / CF검증 / CF주석)
        cf_map 에 journal 블록이 있으면 분개장 직접법 시트를 붙인다
        (현금귀속표 / 직접법CF / 경유계정추적 / 선입력초안 / 분개장_확인목록)
        기준이 kifrs1118 이면 제1118호 표시 시트(공시용(CF)_1118)를 맨 앞에 붙인다.
        그것이 공시용 현금흐름표이고, 공시용(CF) 는 종전 기준 표시(전환 대사·비교용)로 남는다
    [6] --dart-year 를 주면 전기 공시를 받아 3시트를 더 붙인다
        (전기공시CF / 공시CF_전기양식 / CF주석_전기양식)
        인증키가 없으면 보관한 전기 공시 엑셀로 --prior-file --prior-sheet [--prior-notes-sheet]
        (공시CF_전기양식 / CF주석_전기양식)
    [7] 산출 엑셀을 pycel 로 다시 계산해 엔진과 대사한다 (pycel 이 없으면 건너뛰고 크게 알린다)
    --log 실행기록.txt 를 주면 화면 출력을 그 파일에도 남긴다

실행

    python cf_run.py --map cf_map.json --alloc cf_alloc.json --out 산출물.xlsx

    python cf_run.py --map cf_map.json --alloc cf_alloc.json --out 산출물.xlsx \
                     --basis kifrs1118          (--ifrs1118 은 같은 뜻의 옛 이름)

    python cf_run.py --map cf_map.json --alloc cf_alloc.json --out 산출물.xlsx \
                     --dart-corp "회사이름" --dart-year 2024 --notes

입력 두 개

    cf_map.json    정산표 파일 경로와 시트·행·열 위치. 회사마다 한 번 만든다
    cf_alloc.json  원장·명세서 근거로 확정한 배분. {"allocations":[...],
                   "direct_checks":[...], "inputs":{...}}
                   판단 기준은 `현금흐름표_작업지시서.md` 를 따른다

종료코드
    0 성공 / 1 검증 불통과 / 2 입력 오류
"""
from __future__ import unicode_literals

import argparse
import io
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "engine"))
sys.path.insert(0, HERE)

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


def die(msg, code=2):
    sys.stdout.write("%s\n" % msg)
    raise SystemExit(code)


class _Tee(object):
    """화면에 찍는 것을 실행 기록 파일에도 같이 쓴다 (--log)."""

    def __init__(self, stream, path):
        self.stream = stream
        self.f = io.open(path, "w", encoding="utf-8")

    def write(self, s):
        self.stream.write(s)
        self.f.write(s)
        self.f.flush()

    def flush(self):
        self.stream.flush()
        self.f.flush()

    def __getattr__(self, k):
        return getattr(self.stream, k)


def resolve_basis(arg, ifrs1118, inputs, cmap):
    """작성 기준을 정한다. (기준, 출처) 를 돌려준다. 못 정하면 멈춘다.

    --basis 가 이긴다. 없으면 inputs.회계정책.기준, 그다음 cf_map meta.basis, meta.gaap.
    --ifrs1118 은 --basis kifrs1118 의 옛 이름이다.
    """
    from cf_1118 import norm_basis, BASES, BASIS_LABEL
    if arg is not None and norm_basis(arg) is None:
        die("--basis '%s' 를 모른다. %s 중 하나다 (ifrs·ifrs1118 표기도 받는다)"
            % (arg, " | ".join(BASES)))
    want = norm_basis(arg) if arg else None
    if ifrs1118:
        if want and want != "kifrs1118":
            die("--ifrs1118 과 --basis %s 가 서로 다르다. 하나만 준다" % want)
        want = "kifrs1118"
    if want:
        return want, ("--ifrs1118" if ifrs1118 and not arg else "--basis")
    pol = ((inputs or {}).get("회계정책") or {}).get("기준")
    if norm_basis(pol):
        return norm_basis(pol), "inputs.회계정책.기준"
    meta = cmap.get("meta") or {}
    for k in ("basis", "gaap"):
        if norm_basis(meta.get(k)):
            return norm_basis(meta.get(k)), "cf_map meta.%s" % k
    die("작성 기준을 정하지 못했다. --basis 로 준다 (스킬은 실행할 때 기준을 묻는다)\n"
        + "".join("  --basis %-10s %s\n" % (k, BASIS_LABEL[k]) for k in BASES)
        + "inputs.회계정책.기준 에 같은 값을 적어 두면 다음부터는 묻지 않는다")


def engine_gaap(basis, cmap):
    """엔진(build_cf)이 쓰는 기준 코드. 공시용(CF) 는 언제나 당기순이익에서 출발해 만든다.

    kifrs1118 이어도 엔진은 종전 K-IFRS 로 돌고, 제1118호 표는 cf_1118 이 같은 배분으로
    다시 그린다. cf_map 이 이미 ifrs1118 이면 그대로 둔다.
    """
    g = str((cmap.get("meta") or {}).get("gaap", "ifrs")).lower().replace("-", "")
    if basis == "kgaap":
        return "kgaap"
    if basis == "kifrs1118" and "1118" in g:
        return g
    return "ifrs"


def main():
    ap = argparse.ArgumentParser(
        description="정산표에서 현금흐름표 엑셀까지 한 번에")
    ap.add_argument("--map", required=True, help="cf_map.json")
    ap.add_argument("--alloc", action="append", default=[],
                    help="근거 배분 JSON. 여러 번 줄 수 있다")
    ap.add_argument("--out", required=True, help="산출 엑셀 경로")
    ap.add_argument("--work", help="cf_work.json 저장 경로 (기본: --out 옆)")
    ap.add_argument("--gate", choices=("strict", "mark"), default="strict",
                    help="strict 는 검증 불통과 시 엑셀을 만들지 않는다 (기본)")
    ap.add_argument("--dart-corp", help="전기 공시를 받을 회사 이름")
    ap.add_argument("--dart-corp-code", help="DART 고유번호 8자리")
    ap.add_argument("--dart-year", help="전기 사업연도")
    ap.add_argument("--dart-fs", default="OFS", choices=["OFS", "CFS"])
    ap.add_argument("--dart-reprt", default="11011")
    ap.add_argument("--notes", action="store_true",
                    help="전기 주석 표까지 받아 'CF주석_전기양식' 시트를 만든다")
    ap.add_argument("--log", help="화면 출력을 이 파일에도 남긴다 (실행 기록). 예: 실행기록.txt")
    ap.add_argument("--prior-file",
                    help="보관한 전기 공시 엑셀 (DART 인증키 없이 전기 양식을 쓸 때). 예: 실습자료 14")
    ap.add_argument("--prior-sheet", help="그 파일의 전기 현금흐름표 시트 (예: 반기CF_제20기반기)")
    ap.add_argument("--prior-notes-sheet", help="그 파일의 전기 현금흐름 주석 시트 (예: 반기주석_제20기반기)")
    ap.add_argument("--basis",
                    help="작성 기준 kifrs | kifrs1118 | kgaap. inputs.회계정책.기준 보다 앞선다")
    ap.add_argument("--ifrs1118", action="store_true",
                    help="--basis kifrs1118 의 옛 이름. 제1118호 표시 시트가 공시용이 된다")
    ap.add_argument("--operating-profit", type=float,
                    help="손익계산서의 제1118호 영업이익. 주면 산출값과 대사한다")
    a = ap.parse_args()
    # 전기 공시 파일은 엑셀을 만들기 전에 확인한다. 잘못 준 것을 다 만든 뒤에야 알면 [7] 이 빠진다
    if a.prior_file:
        if not a.prior_sheet:
            die("--prior-file 을 주면 --prior-sheet 로 전기 현금흐름표 시트 이름도 준다", 2)
        if not os.path.exists(a.prior_file):
            die("전기 공시 파일이 없다: %s" % a.prior_file, 2)
        try:
            from openpyxl import load_workbook as _lw
            _names = _lw(a.prior_file, read_only=True).sheetnames
        except Exception as e:
            die("전기 공시 파일을 열지 못했다 (%s). .xlsx 로 저장한 파일을 준다: %s" % (e, a.prior_file), 2)
        for _sh in [a.prior_sheet] + ([a.prior_notes_sheet] if a.prior_notes_sheet else []):
            if _sh not in _names:
                die("전기 공시 파일에 '%s' 시트가 없다. 있는 시트: %s" % (_sh, ", ".join(_names)), 2)
    if a.log:
        sys.stdout = _Tee(sys.stdout, a.log)
        sys.stdout.write("실행 기록: %s\n입력: 정산표 설정 %s · 배분 %s%s\n" % (
            a.log, a.map, ", ".join(a.alloc) or "(없음)",
            (" · 전기 공시 %s!%s" % (a.prior_file, a.prior_sheet)) if a.prior_file else ""))

    try:
        from openpyxl import load_workbook
    except ImportError:
        die("openpyxl 이 없다.  pip install openpyxl\n"
            "   키트 폴더의 설치.py 가 확인하고 깐다. 맥 홈브루 파이썬처럼 pip 이 막힌 환경(PEP 668)이면 "
            "설치.py --전용환경 을 돌리고, 거기서 알려 주는 파이썬으로 다시 실행한다")

    from cf_common import load_json, load_account_map
    from build_cf import Builder
    import cf_verify

    if not os.path.exists(a.map):
        die("cf_map.json 이 없다: %s" % a.map)
    cmap = load_json(a.map)
    src = cmap.get("source_file")
    if src and not os.path.isabs(src):
        # build_cf 와 같게 cf_map.json 옆을 기준으로 본다 (예제·회귀 사례는 상대경로다)
        src = os.path.join(os.path.dirname(os.path.abspath(a.map)), src)
    if not src or not os.path.exists(src):
        die("정산표 파일을 찾지 못했다. cf_map.json 의 source_file 을 확인한다: %s" % src)

    given, checks, inputs = [], [], None
    for p in a.alloc:
        if not os.path.exists(p):
            die("배분 파일이 없다: %s" % p)
        d = load_json(p)
        given += (d.get("allocations") or [])
        checks += (d.get("direct_checks") or [])
        if d.get("inputs"):
            inputs = d["inputs"]

    # ── [0] 작성 기준. 스킬이 실행할 때 묻고 --basis 나 inputs 로 넘긴다
    from cf_1118 import norm_basis, BASIS_LABEL
    basis, basis_src = resolve_basis(a.basis, a.ifrs1118, inputs, cmap)
    sys.stdout.write("[0] 작성 기준: %s  (%s, %s)\n" % (BASIS_LABEL[basis], basis, basis_src))
    pol_basis = norm_basis(((inputs or {}).get("회계정책") or {}).get("기준"))
    map_gaap = str((cmap.get("meta") or {}).get("gaap", "ifrs")).lower().replace("-", "")
    gaap_override = None
    if basis_src in ("--basis", "--ifrs1118"):
        if pol_basis and pol_basis != basis:
            sys.stdout.write("    inputs.회계정책.기준 '%s' 대신 %s 를 쓴다 (작업파일에 그렇게 남긴다)\n"
                             % (pol_basis, basis))
        eg = engine_gaap(basis, cmap)
        if eg != ("kgaap" if map_gaap in ("kgaap", "gaap") else
                  map_gaap if "1118" in map_gaap else "ifrs"):
            gaap_override = eg
            cmap.setdefault("meta", {})["gaap"] = eg
            sys.stdout.write("    cf_map meta.gaap '%s' 대신 엔진을 %s 로 돌린다\n" % (map_gaap, eg))
        if inputs is not None:
            inputs = dict(inputs)
            inputs["회계정책"] = dict(inputs.get("회계정책") or {}, 기준=basis)
    elif basis_src == "inputs.회계정책.기준":
        fam = "kgaap" if basis == "kgaap" else "ifrs"
        mfam = "kgaap" if map_gaap in ("kgaap", "gaap") else "ifrs"
        if fam != mfam:
            sys.stdout.write("    !! inputs 기준 %s 와 cf_map meta.gaap %s 가 다르다. 엔진은 cf_map 을 "
                             "따른다. --basis 로 하나로 정한다\n" % (basis, map_gaap))
    if basis == "kifrs1118":
        sys.stdout.write("    공시용(CF)_1118 이 공시용 현금흐름표다. 공시용(CF) 는 종전 기준 표시로 "
                         "남겨 전환을 대사한다\n")

    # ── [1][2] 정산표 읽기 + 엔진
    sys.stdout.write("[1] 정산표를 읽는다: %s\n" % os.path.basename(src))
    b = Builder(load_workbook(src), load_workbook(src, data_only=True),
                cmap, load_account_map())
    b.read_wtb()
    sys.stdout.write("    계정 %d개\n" % len(b.accounts))
    if b.bad_cells:
        # 숫자 칸의 문자열은 엔진이 읽더라도 산출 엑셀의 수식이 #VALUE! 가 되고, 못 읽는 표기는
        # 0 으로 들어가 대차가 틀어진다. 어느 칸인지 알리고 멈춘다
        sys.stdout.write("    !! 정산표 잔액 칸에 숫자가 아닌 값이 %d곳 있다\n" % len(b.bad_cells))
        for x in b.bad_cells:
            sys.stdout.write("       %s!%s  %s  값 %r  (%s)\n" % (
                x["sheet"], x["cell"], x["account"], x["value"],
                "숫자로 읽히지만 문자열이다" if x["readable"] else "숫자로 읽을 수 없다"))
        die("정산표의 위 칸을 숫자로 바꾼 뒤 다시 돌린다 (음수는 -1234 로, 없는 금액은 0 이나 빈칸으로).\n"
            "문자열이 남아 있으면 산출 엑셀의 수식이 계산되지 않는다", 2)

    # ── [1-1] 입력 점검. 엔진을 돌리기 **전에** 사무 오류를 거부한다.
    # 계정명 오타·빈 basis·부호 반전·비현금 짝·회계정책 어긋남. 손으로 쓴 배분의
    # 오류는 대부분 이 유형이고, 엔진 뒤에서 잡으면 검증을 여러 번 다시 돌린다.
    import cf_preflight
    sys.stdout.write("[1-1] ")
    pf_bad, pf_warn = cf_preflight.check(b.accounts, given, inputs)
    if not cf_preflight.report(pf_bad, pf_warn, len(given)):
        die("입력 점검을 통과하지 못했다. 위 항목을 고친 뒤 다시 돌린다.\n"
            "엔진은 돌리지 않았다 — 틀린 입력으로 만든 결과는 원인을 감춘다", 1)

    sys.stdout.write("[2] 근거 배분 %d건을 넣고 엔진을 돌린다\n" % len(given))
    eng = b.run_engine(given)
    sys.stdout.write(eng.report() + "\n")

    # ── [3] cf_work.json
    work_path = a.work or os.path.join(
        os.path.dirname(os.path.abspath(a.out)), "cf_work.json")
    doc = {
        "meta": {"entity": (cmap.get("meta") or {}).get("entity", ""),
                 "cur_end": (cmap.get("meta") or {}).get("cur_end", ""),
                 "pri_end": (cmap.get("meta") or {}).get("pri_end", ""),
                 "cur_period_label": (cmap.get("meta") or {}).get("cur_period_label", ""),
                 "pri_period_label": (cmap.get("meta") or {}).get("pri_period_label", ""),
                 "net_income": b.read_net_income(),
                 "basis": basis, "basis_source": basis_src},
        "accounts": [{"account": x["account"], "side": x["side"],
                      "cur": x["cur"], "pri": x["pri"],
                      "is_cash": bool(x["is_cash"])} for x in b.accounts],
        "allocations": [{"account": x.account, "group": x.group, "tag": x.tag,
                         "amount": x.amount, "source": x.source,
                         "basis": x.basis} for x in eng.allocs],
    }
    # 손익 모집단. 분류 오류(손익조정을 투자·재무로 옮기는 것)를 잡는 유일한
    # 독립 증거다. 계정별 항등식은 그룹만 바뀌면 그대로 닫힌다.
    try:
        doc["pl"] = b.pl_population()
    except Exception as e:
        sys.stdout.write("    손익 모집단을 못 뽑았다 (%s). 분류 대사는 건너뛴다\n" % e)
    # 엔진이 근거 없이 남긴 잔액. 어디서 막혔는지 알아야 정확히 요청할 수 있다.
    if getattr(eng, "unexplained", None):
        doc["unexplained"] = [
            {"account": x.get("account"), "amount": float(x.get("amount") or 0),
             "note": x.get("note") or x.get("reason") or ""}
            for x in eng.unexplained]

    # 분개장. 활동 사이에서만 옮긴 분류 오류를 잡는 독립 원천이다.
    # cf_journal 은 경유 계정까지 거래처 층으로 따라가 직접법을 낸다. 못 돌면
    # 상대계정만 세는 cf_cash_ledger 로 물러선다.
    journal_res = None
    if cmap.get("journal"):
        base = os.path.dirname(os.path.abspath(a.map))
        try:
            import cf_journal
            pol = (inputs or {}).get("회계정책") or {}
            # 분개장은 **종전 기준 표시**(배분)와 대사한다. 제1118호 표는 cf_1118 이 같은 배분으로
            # 따로 그리므로, 분개장에는 회사 회계정책 문구대로 이자·배당을 가르게 한다
            jb = pol.get("기준") or (cmap.get("meta") or {}).get("gaap")
            if basis_src in ("--basis", "--ifrs1118") or norm_basis(jb) == "kifrs1118":
                jb = "kgaap" if basis == "kgaap" else "ifrs"
            journal_res = cf_journal.run(
                cmap["journal"], base, accounts=doc["accounts"], inputs=inputs,
                basis=jb, allocations=doc["allocations"])
            doc["journal_cf"] = cf_journal.summary_for_work(
                journal_res, doc["allocations"], gate=cmap["journal"].get("gate", "fail"))
            jpath = os.path.join(os.path.dirname(os.path.abspath(work_path)), "cf_journal.json")
            with io.open(jpath, "w", encoding="utf-8") as f:
                json.dump(cf_journal.result_json(journal_res), f, ensure_ascii=False,
                          indent=1, default=str)
            doc["journal_cf"]["file"] = os.path.basename(jpath)
            jt = doc["journal_cf"]["totals"]
            sys.stdout.write("    분개장: 전표 %d개 (현금 %d개) · 직접법 영업 %s · 투자 %s · 재무 %s\n"
                             % (journal_res["meta"]["vouchers"], journal_res["meta"]["cash_vouchers"],
                                "{:,.0f}".format(jt.get("영업", 0)), "{:,.0f}".format(jt.get("투자", 0)),
                                "{:,.0f}".format(jt.get("재무", 0))))
        except (SystemExit, Exception) as e:
            journal_res = None
            sys.stdout.write("    분개장 직접법을 못 냈다 (%s). 상대계정 현금 원장으로 물러선다\n" % e)
            try:
                import cf_cash_ledger
                led, st = cf_cash_ledger.build(cmap["journal"], base)
                doc["cash_ledger"] = led
                sys.stdout.write("    현금 원장: 전표 %d개, 상대계정 %d개, 귀속 합계 %s\n"
                                 % (st["cash_vouchers"], len(led),
                                    "{:,.0f}".format(st["attributed"])))
            except SystemExit as e2:
                sys.stdout.write("    현금 원장을 못 읽었다: %s\n" % e2)
            except Exception as e2:
                sys.stdout.write("    현금 원장 처리 중 오류: %s\n" % e2)
    if checks:
        doc["direct_checks"] = checks
    if inputs:
        doc["inputs"] = inputs
    with io.open(work_path, "w", encoding="utf-8") as f:
        json.dump(doc, f, ensure_ascii=False, indent=1)
    sys.stdout.write("[3] 작업파일: %s  (배분 %d건)\n"
                     % (work_path, len(doc["allocations"])))

    # ── [4] 검증. 여기서 막는다
    sys.stdout.write("[4] 검증\n")
    res, stats = cf_verify.verify(doc)
    if not stats:
        die("\n".join(res.errors))
    sys.stdout.write(cf_verify.report(doc, res, stats) + "\n")
    if not res.ok:
        if a.gate == "strict":
            die("검증을 통과하지 못했다. 위 항목을 해결한 뒤 다시 돌린다.\n"
                "엑셀은 만들지 않았다. 틀린 현금흐름표가 완성돼 보이지 않게 하려는 것이다.", 1)
        sys.stdout.write("!! 검증 불통과인데 --gate mark 라 계속한다\n")
    verify_failed = not res.ok

    # ── [5] 엑셀
    # build 는 원본 정산표를 통째로 복사해 산출물을 새로 만든다. 이전 실행이
    # 붙여 둔 DART 시트(전기공시CF 등)는 여기서 사라지고, --dart 인자를 다시
    # 줘야 재생성된다. 모르고 잃으면 찾기 어려우니 미리 알린다.
    if os.path.exists(a.out) and not a.prior_file and not (a.dart_year and (a.dart_corp or a.dart_corp_code)):
        try:
            gone = [n for n in load_workbook(a.out, read_only=True).sheetnames
                    if n in ("전기공시CF", "공시CF_전기양식", "CF주석_전기양식")]
            if gone:
                sys.stdout.write("    주의: 기존 파일의 %s 시트는 재생성으로 "
                                 "사라진다. 유지하려면 --dart-* 인자를 같이 준다\n"
                                 % ", ".join(gone))
        except Exception:
            pass
    sys.stdout.write("[5] 엑셀을 만든다\n")
    import build_cf
    argv = ["build_cf.py", "--map", a.map, "--out", a.out, "--gate", a.gate]
    for p in a.alloc:
        # build_cf 는 상대경로를 cf_map.json 옆으로 푼다. 여기서는 이미 현재 폴더 기준으로
        # 열었으니 절대경로로 넘겨야 같은 파일을 읽는다 (다른 폴더에서 돌릴 때 경로가 두 번 붙었다)
        argv += ["--alloc", os.path.abspath(p)]
    if gaap_override:
        argv += ["--gaap", gaap_override]
    old = sys.argv
    try:
        sys.argv = argv
        build_cf.main()
    except PermissionError as e:
        die("산출 파일을 쓸 수 없다: %s\n"
            "엑셀에서 열어 둔 채로는 덮어쓰지 못한다. 닫고 다시 돌리거나\n"
            "--out 에 다른 이름을 준다.\n"
            "검증은 이미 통과했으므로 배분은 다시 안 해도 된다" % e, 2)
    finally:
        sys.argv = old

    # ── [5-1] 분개장 직접법 시트. 공시용(CF) 를 수식으로 물고 대사한다
    want_1118 = basis == "kifrs1118"
    want_notes = basis in ("kifrs", "kifrs1118")
    disc = None
    conv = None
    if journal_res is not None or want_1118 or want_notes:
        try:
            wb = load_workbook(a.out)
            disc = next((n for n in wb.sheetnames if "공시용" in n and "CF" in n
                         and "1118" not in n), None)
            if journal_res is not None:
                import cf_journal
                cf_journal.write_all(wb, journal_res, disclosure_sheet=disc)
                sys.stdout.write("[5-1] 분개장 직접법 시트를 붙였다 (현금귀속표 %d개 행)\n"
                                 % len(journal_res["pieces"]))
            # ── [5-2] 제1118호 표시. 이 기준에서는 이 시트가 공시용이라 맨 앞에 둔다
            if want_1118:
                import cf_1118
                conv = cf_1118.convert(doc, a.operating_profit)
                cf_1118.write_sheet(wb, conv, doc["meta"].get("entity", ""), disc, period_label=doc["meta"].get("cur_period_label", ""))
                cf_1118.make_primary(wb, disc)
                doc["ifrs1118"] = cf_1118.summary(conv)
                with io.open(work_path, "w", encoding="utf-8") as f:
                    json.dump(doc, f, ensure_ascii=False, indent=1)
                sys.stdout.write("[5-2] 제1118호 표시 시트를 맨 앞에 붙였다 (%s = 공시용, %s = 종전 기준 "
                                 "표시)\n%s\n" % (cf_1118.SHEET, disc, cf_1118.report(conv)))
            # ── [5-3] 기준별 주석 초안. 'CF주석 검토' 는 정산표 열을 문 검토 시트로 남긴다
            if want_notes:
                import cf_notes
                after = "CF주석 검토" if "CF주석 검토" in wb.sheetnames else disc
                nres = cf_notes.build(wb, doc, basis, conv=conv, after=after)
                if want_1118 and "CF주석 검토" in wb.sheetnames:
                    wb["CF주석 검토"]["A2"] = ("현금흐름표(CF) 주석 검토 (종전 기준 표시 기반. "
                                              "제1118호 주석 초안은 %s)" % cf_notes.SHEET[basis])
                sys.stdout.write("[5-3] 주석 초안 시트를 붙였다\n%s\n" % cf_notes.report(nres))
            if disc and disc in wb.sheetnames and doc.get("meta", {}).get("cur_period_label"):
                _pl = doc["meta"]["cur_period_label"]
                _en = doc["meta"].get("entity", "")
                if _pl not in str(wb[disc]["B2"].value or ""):
                    wb[disc]["B2"].value = ("%s  (%s)" % (_en, _pl)).strip()
            wb.properties.creator = "현금흐름표 작성키트"
            wb.properties.lastModifiedBy = None
            wb.save(a.out)
        except PermissionError as e:
            die("산출 파일을 쓸 수 없다: %s. 엑셀에서 닫고 다시 돌린다" % e, 2)

    # ── [6] 전기 공시 (선택). 보관한 전기 공시 파일이 있으면 그것으로, 없으면 DART 로
    if a.prior_file:
        sys.stdout.write("\n[6] 전기 공시 양식을 파일에서 읽는다: %s\n" % a.prior_file)
        import dart_cf
        try:
            dart_cf.offline_prior(a.prior_file, a.prior_sheet, a.prior_notes_sheet,
                                  work_path, a.out)
        except PermissionError as e:
            die("산출 파일을 쓸 수 없다: %s. 엑셀에서 닫고 다시 돌린다" % e, 2)
        except Exception as e:
            sys.stdout.write("전기 양식을 읽지 못했다: %s\n엑셀은 이미 만들어졌다. 전기 대조 시트만 빠진다\n" % e)
        if want_1118:
            import cf_1118
            wb = load_workbook(a.out)
            if cf_1118.make_primary(wb, disc):
                wb.save(a.out)
    elif a.dart_year and (a.dart_corp or a.dart_corp_code):
        sys.stdout.write("\n[6] 전기 공시를 받는다\n")
        import dart_cf
        argv = ["dart_cf.py", "--year", a.dart_year, "--fs", a.dart_fs,
                "--reprt", a.dart_reprt, "--work", work_path,
                "--out-xlsx", a.out]
        argv += (["--corp-code", a.dart_corp_code] if a.dart_corp_code
                 else ["--corp", a.dart_corp])
        if a.notes:
            argv.append("--notes")
        old = sys.argv
        try:
            sys.argv = argv
            dart_cf.main()
        except dart_cf.Fail as e:
            sys.stdout.write("전기 공시를 받지 못했다: %s\n"
                             "엑셀은 이미 만들어졌다. 전기 대조 시트만 빠진다\n" % e)
        finally:
            sys.argv = old
        # 전기 공시 시트는 맨 앞에 끼어든다. 제1118호 기준이면 공시용 시트를 다시 맨 앞으로
        if want_1118:
            try:
                import cf_1118
                wb = load_workbook(a.out)
                if cf_1118.make_primary(wb, disc):
                    wb.save(a.out)
            except PermissionError as e:
                die("산출 파일을 쓸 수 없다: %s. 엑셀에서 닫고 다시 돌린다" % e, 2)

    from cf_common import scrub_docprops
    scrub_docprops(a.out)

    # ── [7] 산출물 재계산 대사. 엔진이 맞아도 엑셀은 틀릴 수 있다.
    # 태그 병합·직접법 라벨 불일치·파일 교체 실패 — 셋 다 검증을 통과한 채
    # 산출물만 틀릴 수 있는 사례다. 완성된 엑셀을 다시 계산해 엔진과 맞춘다.
    sys.stdout.write("\n[7] 산출 엑셀을 재계산해 엔진과 대사한다\n")
    import cf_recheck
    ok = cf_recheck.run(a.out, work_path)
    if ok is False:
        die("산출 엑셀이 엔진과 일치하지 않는다. 위 표의 '차이' 항목이 출력 층의\n"
            "결함이다. 검증(cf_verify)은 엔진 숫자만 보므로 이것을 못 잡는다.\n"
            "파일은 만들어졌지만 배포하면 안 된다", 1)

    # ── [7-1] 제1118호 전환 잔차. 0 이 아니면 투자·재무 범주 손익 중 현금흐름표에서
    # 되돌리지 않은 것이 영업활동에 남아 있다. 엑셀은 엔진과 같아도 표는 틀렸다
    if conv is not None and abs(float(conv.get("resid") or 0)) > 0.5:
        die("제1118호 전환 잔차 %s 이 남았다. 공시용(CF)_1118 을 그대로 쓰면 안 된다.\n"
            "투자·재무 범주 손익(이자수익·배당금수익·지분법손익·이자비용 등) 가운데 종전 기준\n"
            "표에서 조정하지 않은 것이 있다. 그 현금(예: 이자 수취)을 찾아 배분을 고친다.\n"
            "같은 배분을 --basis kifrs 로 돌린 종전 기준 산출물은 영향을 받지 않는다"
            % "{:,.0f}".format(float(conv["resid"])), 1)

    try:
        names = load_workbook(a.out, read_only=True).sheetnames
        sys.stdout.write("\n산출 시트 %d개: %s\n" % (len(names), " / ".join(names)))
    except Exception:
        pass
    if verify_failed:
        # --gate mark 는 엑셀을 만들어 보여 줄 뿐 통과가 아니다. 종료코드는 검증 결과를 따른다
        sys.stdout.write("\n!! 검증 불통과 상태로 만든 파일이다 (--gate mark): %s\n"
                         "   [4] 의 「맞지 않는 것」을 해결하기 전에는 쓰지 않는다. 종료코드 1\n" % a.out)
        return 1
    sys.stdout.write("\n완료: %s\n" % a.out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
