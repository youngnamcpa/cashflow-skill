"""결함별 회귀 시험. 1.7.0 에서 고친 결함(F01~F17)을 가상 회사 자료로 고정한다.

    python tests/regressions.py        종료코드 0 = 전부 기대대로 (끝에 「불일치 0건」)

입력은 전부 가상 회사다. 정산표 쪽은 예제 「한빛코어_별도」를 임시 폴더에 복사해 한 군데씩 바꾸고,
재무제표 쪽은 가상 회사 ㈜가람테크의 재무제표를 그 자리에서 만든다. 실제 회사 파일은 쓰지 않는다.

  F01  예금처럼 보이는 이름인데 현금도 제외도 아닌 자산 → 잔여를 넣지 않고 멈춘다.
       cf_map.json 의 cash_accounts 로 현금이라고 지정하면 통과한다. 현금 제외 목록(사용제한예금 등)은
       묻지 않고 투자활동 금융상품으로 추정한다
  F02  사전에 없는 계정을 기본값(영업 운전자본)으로 조용히 닫지 않는다. cf_alloc.json 에 적으면 통과한다
  F03  사전이 투자·재무 계정으로 보는 계정을 다른 활동에 배분하면 사전 점검이 막는다.
       사전 규칙의 자산·부채 측이 계정과 다르면(부채 예수보증금·하자보수보증금) 막지 않는다.
       활동 혼합 계정의 투자·재무 배분 합이 잔액 증감과 다르면 막는다.
       분개장 없이 통과하면 「분류 미검증」 줄이 붙는다
  F04  --gate mark 로 검증 불통과 상태의 파일을 만들면 종료코드가 1 이다
  F05  차감 계정의 내역 열이 비고 본 열에 순액만 있을 때 순액을 차감 계정 금액으로 읽지 않는다
  F06  결손금 무리 머리가 수식이어도 무리 합계로 보고 뺀다
  F07  번호 없는 상위 계정 아래 들여쓴 세부 계정이 있으면 상위 줄을 뺀다
  F08  양수로 적은 「당기순손실」을 손실로 읽는다. 이익잉여금이 늘었으면 추정하지 않고 종료코드 1
  F09  계정명 접두 번호 정리를 엔진과 cf_wtb 가 한 함수로 쓴다. I·V·X 로 시작하는 실제 계정명은 깎지 않는다
  F10  잔액 칸에 숫자가 아닌 글자가 있으면 0 으로 읽지 않고 종료코드 2 로 멈춘다
  F11  원본 재무제표 자체가 안 맞을 때와 원본 합계만 틀릴 때를 구분해 말한다
  F12  제목 줄의 회사명·기준일을 읽는다
  F13  매출원가 아래 재고 증감 내역(기초·당기·기말)을 손익 명세에서 뺀다
  F14  산출 엑셀의 문서 속성에 작성 도구 이름이 남지 않는다
  F15  제1118호 영업이익 산출 줄 이름에 (+)/(-) 를 겹쳐 달지 않고, 운전자본 줄 이름이 본문·주석에서 같고,
       주석의 전기 키인 칸은 0 이 아니라 빈칸이다
  F16  원문으로 확인하지 못한 개정 제1007호 문단 번호를 산출물에 적지 않는다
  F17  openpyxl 이 없을 때 설치.py 를 안내한다
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KIT = os.path.join(ROOT, "dist", "cashflow-reader", "skills", "cashflow", "kit")
HB = os.path.join(ROOT, "examples", "한빛코어_별도")
sys.path.insert(0, os.path.join(KIT, "engine"))
sys.path.insert(0, KIT)
ENV = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1", PYTHONDONTWRITEBYTECODE="1")
TMPS = []


# ------------------------------------------------------------------ 도구
def tmpdir():
    d = tempfile.mkdtemp(prefix="cf_reg_")
    TMPS.append(d)
    return d


def setup(journal=False):
    """한빛코어 예제를 임시 폴더에 복사한다. journal=False 면 분개장 대사를 뗀다."""
    d = tmpdir()
    for f in os.listdir(HB):
        if f.endswith((".xlsx", ".json")):
            shutil.copy(os.path.join(HB, f), d)
    if not journal:
        m = load(d, "cf_map.json")
        m.pop("journal", None)
        save(d, "cf_map.json", m)
    return d


def load(d, f):
    with open(os.path.join(d, f), encoding="utf-8") as fp:
        return json.load(fp)


def save(d, f, o):
    with open(os.path.join(d, f), "w", encoding="utf-8") as fp:
        json.dump(o, fp, ensure_ascii=False, indent=1)


def find(al, **kw):
    return [x for x in al if all(x.get(k) == v for k, v in kw.items())]


def run(d, basis="kifrs", extra=(), env=None):
    cmd = [sys.executable, "-B", os.path.join(KIT, "cf_run.py"), "--map", "cf_map.json", "--alloc", "cf_alloc.json",
           "--out", "out.xlsx", "--basis", basis] + list(extra)
    p = subprocess.run(cmd, cwd=d, env=env or ENV, capture_output=True)
    out = p.stdout.decode("utf-8", "replace") + p.stderr.decode("utf-8", "replace")
    return p.returncode, out


def wtb_edit(d, fn):
    from openpyxl import load_workbook
    p = os.path.join(d, "정산표.xlsx")
    wb = load_workbook(p)
    fn(wb["WBS"], wb["WPL"])
    wb.save(p)


def row_of(ws, name):
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 1).value == name:
            return r
    raise KeyError(name)


def bare_builder():
    """정산표 없이 사전 규칙만 쓰는 Builder (rule_of·cash_excluded 시험용)."""
    import build_cf
    with open(os.path.join(KIT, "references", "account_map.json"), encoding="utf-8") as fp:
        amap = json.load(fp)
    b = build_cf.Builder.__new__(build_cf.Builder)
    b.amap, b.cmap = amap, {}
    b.rules = sorted(amap["rules"], key=lambda x: len(x["pattern"]), reverse=True)
    return b


def expect(errs, cond, msg):
    if not cond:
        errs.append(msg)


TITLE = "회사명 : (주)가람테크"
PL = [("매출액", 1000), ("매출원가", 600), ("판매비와관리비", 300), ("Ⅹ. 당기순이익", 100)]
BAL = [("자산",), ("보통예금", None, 1000, None, 900), ("자산총계", None, 1000, None, 900),
       ("부채",), ("미지급금", None, 300, None, 300), ("부채총계", None, 300, None, 300),
       ("자본",), ("보통주자본금", None, 1000, None, 1000), ("미처리결손금", None, -300, None, -400),
       ("자본총계", None, 700, None, 600), ("부채및자본총계", None, 1000, None, 900)]


def make_fs(d, bs, pl, title=TITLE, head=("과      목", "제 5(당)기", None, "제 4(전)기", None)):
    """가상 회사 재무제표 엑셀을 만든다. 금액은 내역 열(B·D)과 본 열(C·E) 두 줄 양식이다."""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "재무상태표"
    ws["A1"] = "재 무 상 태 표"
    ws["A2"] = "제 5 기 2026년 12월 31일 현재"
    ws["A3"] = title
    ws.append([])
    ws.append(list(head))
    ws.append([None, "금액", None, "금액", None])
    for r in bs:
        ws.append(list(r))
    w2 = wb.create_sheet("손익계산서")
    w2.append(["과목", "제 5(당)기"])
    for r in pl:
        w2.append(list(r))
    p = os.path.join(d, "fs.xlsx")
    wb.save(p)
    return p


def run_wtb(d, fs, extra=()):
    cmd = [sys.executable, "-B", os.path.join(KIT, "cf_wtb.py"), "--fs", fs, "--out", os.path.join(d, "wtb.xlsx"),
           "--map", os.path.join(d, "map.json")] + list(extra)
    p = subprocess.run(cmd, cwd=d, env=ENV, capture_output=True)
    return p.returncode, p.stdout.decode("utf-8", "replace") + p.stderr.decode("utf-8", "replace")


def wtb_rows(d, sheet):
    """만든 정산표의 한 시트를 {계정: (둘째 열, 셋째 열)} 로 읽는다."""
    from openpyxl import load_workbook
    ws = load_workbook(os.path.join(d, "wtb.xlsx"), data_only=True)[sheet]
    return dict((str(ws.cell(r, 1).value), (ws.cell(r, 2).value, ws.cell(r, 3).value))
                for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value)


# ------------------------------------------------------------------ 사례
def f01_deposit_name():
    errs = []
    for nm in ("기업자유예금", "ＣＭＡ"):
        d = setup()
        wtb_edit(d, lambda ws, wp: setattr(ws.cell(row_of(ws, "보통예금"), 1), "value", nm))
        rc, out = run(d)
        expect(errs, rc != 0, "[%s] 현금 여부를 묻지 않고 통과했다 (rc=%d)" % (nm, rc))
        expect(errs, "자동으로 넣지 않은 계정" in out, "[%s] 「자동으로 넣지 않은 계정」 줄이 없다" % nm)
    d = setup()
    wtb_edit(d, lambda ws, wp: setattr(ws.cell(row_of(ws, "보통예금"), 1), "value", "기업자유예금"))
    m = load(d, "cf_map.json")
    m["cash_accounts"] = ["기업자유예금"]
    save(d, "cf_map.json", m)
    rc, out = run(d)
    expect(errs, rc == 0, "cash_accounts 로 지정했는데 통과하지 못했다 (rc=%d)" % rc)
    import build_cf
    for nm, want in (("ＭＭＦ", True), ("정기예금", True), ("RP", True), ("예수금", False), ("선급비용", False)):
        expect(errs, bool(build_cf.Builder.looks_like_deposit(build_cf.Builder, nm)) is want, "looks_like_deposit(%s) != %s" % (nm, want))

    # 사전의 현금 제외 목록에 있는 이름은 묻지 않고 투자활동 금융상품으로 추정한다
    b = bare_builder()
    for nm, kind in (("사용제한예금", "단기금융상품"), ("질권설정예금", "단기금융상품"), ("장기정기적금", "장기금융상품")):
        expect(errs, b.cash_excluded(nm), "cash_excluded(%s) 가 거짓이다" % nm)
        r = b.excluded_deposit_rule(nm)
        expect(errs, r["primary"] == {"g": "INV_OUT", "t": kind + "의 취득"},
               "[%s] 추정 분류가 %s 다 (기대 INV_OUT %s의 취득)" % (nm, r["primary"], kind))
    expect(errs, not b.cash_excluded("기업자유예금"), "cash_excluded(기업자유예금) 가 참이다")
    # 투자활동은 취득·처분 총액이라 잔여를 자동으로 넣지 않는다. 배분을 적으면 통과하고, 어느 쪽이든 현금 여부는 묻지 않는다
    for keep in (True, False):
        d = setup()
        wtb_edit(d, lambda ws, wp: setattr(ws.cell(row_of(ws, "정기예금"), 1), "value", "사용제한예금"))
        a = load(d, "cf_alloc.json")
        for x in find(a["allocations"], account="정기예금"):
            x["account"] = "사용제한예금"
        if not keep:
            a["allocations"] = [x for x in a["allocations"] if x.get("account") != "사용제한예금"]
        save(d, "cf_alloc.json", a)
        rc, out = run(d)
        if keep:
            expect(errs, rc == 0, "제외 목록 예금(사용제한예금)에 투자활동 배분을 적었는데 통과하지 못했다 (rc=%d)" % rc)
        else:
            expect(errs, rc != 0 and "사용제한예금" in out, "배분 없는 사용제한예금 증감을 미설명으로 남기지 않았다 (rc=%d)" % rc)
        expect(errs, "현금 목록에도 제외 목록에도 없다" not in out,
               "제외 목록 예금(사용제한예금)에 현금 여부를 물었다 (배분 %s)" % ("있음" if keep else "없음"))
    return errs


def f02_fallback_default():
    errs = []
    new = "가람별도자산"

    def prep(with_alloc):
        d = setup()
        wtb_edit(d, lambda ws, wp: setattr(ws.cell(row_of(ws, "선급비용"), 1), "value", new))
        a = load(d, "cf_alloc.json")
        mine = find(a["allocations"], account="선급비용")
        if with_alloc:
            for x in mine:
                x["account"] = new
            if not mine:
                from openpyxl import load_workbook
                ws = load_workbook(os.path.join(d, "정산표.xlsx"), data_only=True)["WBS"]
                r = row_of(ws, new)
                a["allocations"].append({"account": new, "group": "WC", "tag": "영업활동 자산·부채의 증감",
                                         "amount": float(ws.cell(r, 2).value or 0) - float(ws.cell(r, 3).value or 0),
                                         "source": "시험", "basis": "선급 성격의 영업 자산 증감"})
        else:
            a["allocations"] = [x for x in a["allocations"] if x not in mine]
        save(d, "cf_alloc.json", a)
        return d

    rc, out = run(prep(False))
    expect(errs, rc != 0, "사전에 없는 계정을 기본값으로 닫고 통과했다 (rc=%d)" % rc)
    expect(errs, "자동으로 넣지 않은 계정" in out and new in out, "넣지 않은 계정 목록에 [%s] 가 없다" % new)
    rc, out = run(prep(True))
    expect(errs, rc == 0, "cf_alloc.json 에 배분을 적었는데 통과하지 못했다 (rc=%d)" % rc)
    return errs


def f03_classification():
    errs = []
    rc, out = run(setup())
    expect(errs, rc == 0, "분개장 없는 기준 실행이 통과하지 못했다 (rc=%d)" % rc)
    expect(errs, "분류 미검증" in out, "분개장 없는 통과에 「분류 미검증」 줄이 없다")
    rc, out = run(setup(journal=True))
    expect(errs, rc == 0 and "분류 미검증" not in out, "분개장 대사를 했는데 「분류 미검증」이 붙었다 (rc=%d)" % rc)

    d = setup()
    a = load(d, "cf_alloc.json")
    for x in find(a["allocations"], group="INV_OUT", tag="유형자산의 취득"):
        x["group"] = "FIN_OUT"
    save(d, "cf_alloc.json", a)
    rc, out = run(d)
    expect(errs, rc != 0 and "사전은 이 계정을" in out, "유형자산 취득을 재무유출로 적었는데 막지 않았다 (rc=%d)" % rc)

    d = setup()
    a = load(d, "cf_alloc.json")
    for x in find(a["allocations"], account="단기차입금", group="FIN_OUT"):
        x["group"], x["tag"] = "WC", "영업활동 자산·부채의 증감"
    save(d, "cf_alloc.json", a)
    rc, out = run(d)
    expect(errs, rc != 0 and "사전은 이 계정을" in out, "차입금 상환을 운전자본으로 적었는데 막지 않았다 (rc=%d)" % rc)

    d = setup()
    a = load(d, "cf_alloc.json")
    al = a["allocations"]
    al[:] = [x for x in al if x.get("tag") != "유형자산 취득 미지급금"]
    find(al, account="기계장치", group="INV_OUT")[0]["amount"] -= 136000000
    al.append({"account": "미지급금", "group": "WC", "tag": "영업활동 자산·부채의 증감", "amount": 136000000,
               "source": "시험", "basis": "미지급금 증가"})
    save(d, "cf_alloc.json", a)
    rc, out = run(d)
    expect(errs, rc != 0 and "활동 혼합 계정 [미지급금] 대사 불일치" in out,
           "설비 미지급 취득을 현금 취득과 운전자본으로 바꿨는데 막지 않았다 (rc=%d)" % rc)

    # 부채 보증금이 자산 규칙 「보증금」(투자)에 걸려도 사전 점검이 막지 않는다
    import cf_preflight
    b = bare_builder()
    for nm, grp, tag in (("예수보증금", "FIN_IN", "임대보증금의 증가"),
                         ("하자보수보증금", "WC", "영업활동 자산·부채의 증감")):
        rule = b.rule_of(nm)
        expect(errs, bool(rule) and rule.get("side") == "asset",
               "[%s] 사전 규칙이 자산 규칙이 아니다. 시험 전제가 바뀌었다: %s" % (nm, rule))
        acc = [{"account": nm, "side": "liability", "cur": 200.0, "pri": 100.0, "is_cash": False, "rule": rule}]
        al = [{"account": nm, "group": grp, "tag": tag, "amount": 100.0, "basis": "시험"}]
        bad, _ = cf_preflight.check(acc, al, {})
        expect(errs, not any("사전은 이 계정을" in m for m in bad),
               "부채 [%s] 를 %s 로 배분했는데 자산 규칙으로 막았다: %s" % (nm, grp, bad))
    # 측이 같으면 그대로 막는다 (자산 임차보증금을 운전자본으로)
    rule = b.rule_of("임차보증금")
    acc = [{"account": "임차보증금", "side": "asset", "cur": 200.0, "pri": 100.0, "is_cash": False, "rule": rule}]
    al = [{"account": "임차보증금", "group": "WC", "tag": "영업활동 자산·부채의 증감", "amount": -100.0, "basis": "시험"}]
    bad, _ = cf_preflight.check(acc, al, {})
    expect(errs, any("사전은 이 계정을" in m for m in bad), "자산 임차보증금을 운전자본으로 배분했는데 막지 않았다")
    return errs


def f04_gate_mark():
    errs = []
    d = setup()
    a = load(d, "cf_alloc.json")
    x = find(a["allocations"], account="감가상각누계액(구축물)")[0]
    x["group"], x["tag"] = "INV_IN", "유형자산의 처분"
    save(d, "cf_alloc.json", a)
    rc, out = run(d, extra=("--gate", "mark"))
    expect(errs, rc == 1, "--gate mark 로 검증 불통과 파일을 만들고 종료코드가 %d 다 (기대 1)" % rc)
    expect(errs, os.path.exists(os.path.join(d, "out.xlsx")), "--gate mark 인데 파일을 만들지 않았다")
    expect(errs, "검증 불통과 상태로 만든 파일" in out, "검증 불통과 안내 줄이 없다")
    return errs


def f05_contra_blank_inner():
    errs = []
    d = tmpdir()
    fs = make_fs(d, [
        ("자산",), ("Ⅰ. 유동자산", None, 500, None, 500), ("보통예금", None, 500, None, 500),
        ("Ⅱ. 비유동자산", None, 480, None, 400), ("(1) 무형자산", None, 480, None, 400),
        ("특허권", 300, None, 300, None), ("국고보조금-특허권", 20, 280, None, 300), ("상표권", None, 200, None, 100),
        ("자산총계", None, 980, None, 900),
        ("부채",), ("Ⅰ. 유동부채", None, 280, None, 300), ("미지급금", None, 280, None, 300),
        ("부채총계", None, 280, None, 300),
        ("자본",), ("Ⅰ. 자본금", None, 700, None, 600), ("보통주자본금", None, 700, None, 600),
        ("자본총계", None, 700, None, 600), ("부채및자본총계", None, 980, None, 900)], PL)
    rc, out = run_wtb(d, fs)
    expect(errs, rc == 0, "차감 계정 내역 열 공란 양식에서 대차가 안 맞는다고 했다 (rc=%d)" % rc)
    if rc == 0:
        rows = wtb_rows(d, "WBS")
        got = [abs(float(v or 0)) for k, vs in rows.items() if "국고보조금" in k for v in vs]
        expect(errs, 300.0 not in got, "전기 순액 300 을 국고보조금 금액으로 읽었다: %s" % got)
    return errs


def f06_deficit_formula_header():
    """결손금 무리 머리가 수식인 양식. 값 시트와 수식 시트를 따로 만들어 read_bs 에 넣는다
    (openpyxl 로 쓴 수식에는 저장된 계산값이 없어서 명령줄로는 재현할 수 없다)."""
    errs = []
    from openpyxl import Workbook
    import cf_wtb
    body = [("자산",), ("Ⅰ. 유동자산", None, 1000, None, 900), ("보통예금", None, 1000, None, 900),
            ("자산총계", None, 1000, None, 900),
            ("부채",), ("Ⅰ. 유동부채", None, 300, None, 300), ("미지급금", None, 300, None, 300),
            ("부채총계", None, 300, None, 300),
            ("자본",), ("Ⅰ. 자본금", None, 1000, None, 1000), ("보통주자본금", None, 1000, None, 1000),
            ("Ⅳ. 기타포괄손익누계액", None, 50, None, 50), ("매도가능증권평가이익", None, 30, None, 30),
            ("해외사업환산이익", None, 20, None, 20),
            ("Ⅴ. 결손금", None, "F", None, "F"), ("보험수리적손익", None, -20, None, -30),
            ("미처리결손금", None, 330, None, 420),
            ("자본총계", None, 700, None, 600), ("부채및자본총계", None, 1000, None, 900)]

    def sheet(formula):
        wb = Workbook()
        ws = wb.active
        ws.append(["재 무 상 태 표"])
        ws.append([TITLE])
        ws.append(["과      목", "제 5(당)기", None, "제 4(전)기", None])
        ws.append([None, "금액", None, "금액", None])
        for r in body:
            r = list(r)
            if len(r) > 2 and r[2] == "F":
                n = ws.max_row + 1
                r[2] = ("=-C%d+C%d" % (n + 1, n + 2)) if formula else 350
                r[4] = ("=-E%d+E%d" % (n + 1, n + 2)) if formula else 450
            ws.append(r)
        return ws

    bs = cf_wtb.read_bs(sheet(False), sheet(True))
    rows = bs["rows"] if isinstance(bs, dict) else bs[0]
    names = [cf_wtb._bare(x["account"]) for x in rows]
    expect(errs, "결손금" not in names, "수식으로 된 결손금 무리 머리가 계정으로 남았다: %s" % names)
    expect(errs, "기타포괄손익누계액" not in names, "앞 무리 머리가 결손금 무리까지 묶여 계정으로 남았다: %s" % names)
    eq = sum(x["cur"] for x in rows if x.get("section") == "equity")
    expect(errs, abs(eq - 700) < 0.5, "자본 명세 합이 %s 다 (기대 700)" % eq)
    return errs


def f07_indent_hierarchy():
    errs = []
    d = tmpdir()
    fs = make_fs(d, [
        ("자산",), ("I. 유동자산", None, 1000, None, 900), ("  현금및현금성자산", 1000, None, 900, None),
        ("    MMDA", 1000, None, 900, None), ("자산총계", None, 1000, None, 900),
        ("부채",), ("I. 유동부채", None, 300, None, 300), ("  미지급금", 300, None, 300, None),
        ("부채총계", None, 300, None, 300),
        ("자본",), ("I. 자본금", None, 1000, None, 1000), ("  출자금", 1000, None, 1000, None),
        ("V. 이익잉여금(결손금)", None, -300, None, -400), ("  미처분이익잉여금", None, -300, None, -400),
        ("    전기이월이익잉여금", -400, None, -450, None), ("    당기순이익(손실)", 100, None, 50, None),
        ("자본총계", None, 700, None, 600), ("부채및자본총계", None, 1000, None, 900)], PL)
    rc, out = run_wtb(d, fs)
    expect(errs, rc == 0, "들여쓴 세부 계정이 있는 양식에서 상위 줄을 두 번 셌다 (rc=%d)" % rc)
    return errs


def _loss_bs():
    b = []
    for x in BAL:
        if x[0] == "미처리결손금":
            x = ("미처리결손금", None, -500, None, -400)
        elif x[0] == "자본총계":
            x = ("자본총계", None, 500, None, 600)
        elif x[0] == "보통예금":
            x = ("보통예금", None, 800, None, 900)
        elif x[0] in ("자산총계", "부채및자본총계"):
            x = (x[0], None, 800, None, 900)
        b.append(x)
    return b


def f08_loss_label():
    errs = []
    d = tmpdir()
    fs = make_fs(d, _loss_bs(), [("매출액", 500), ("매출원가", 600), ("Ⅹ  . 당  기  순  손  실", 100)])
    rc, out = run_wtb(d, fs)
    expect(errs, rc == 0, "양수로 적은 당기순손실을 손실로 읽지 못했다 (rc=%d)" % rc)
    if rc == 0:
        vals = [v for k, vs in wtb_rows(d, "WPL").items() if "당기순" in k.replace(" ", "") for v in vs
                if isinstance(v, (int, float))]
        expect(errs, vals and abs(vals[0] + 100) < 0.5, "당기순손익이 %s 다 (기대 -100)" % vals)
    # 이름은 당기순손실인데 이익잉여금이 늘었다 (결손 보전 등). 이익으로 추정하지 않고 종료코드 1 로 묻는다
    d = tmpdir()
    fs = make_fs(d, BAL, [("매출액", 1000), ("매출원가", 900), ("Ⅹ. 당기순손실", 100)])
    rc, out = run_wtb(d, fs)
    expect(errs, rc == 1, "양수 당기순손실인데 이익잉여금이 늘었는데 종료코드가 %d 다 (기대 1)" % rc)
    expect(errs, "부호를 정하지 않았다" in out, "이익잉여금 증가 갈래의 안내 문구가 없다")
    return errs


def f09_shared_prefix():
    errs = []
    import cf_common
    import cf_wtb
    keep = ["VAT예수금", "IT자산", "X-ray장비", "V.I.P회원권", "1.5톤차량", "3개월정기예금", "IC카드보증금",
            "VIP고객선수금", "XR장비"]
    strip = [("IX.법인세비용", "법인세비용"), ("Ⅹ. 당기순이익", "당기순이익"), ("V. 이익잉여금", "이익잉여금"),
             ("(1) 무형자산", "무형자산"), ("1. 매출채권", "매출채권"), ("Ⅰ.유동자산", "유동자산")]
    for nm in keep:
        expect(errs, cf_common.norm_account(nm) == nm, "norm_account 가 [%s] 를 [%s] 로 깎았다"
               % (nm, cf_common.norm_account(nm)))
        expect(errs, cf_wtb._bare(nm) == nm, "cf_wtb 가 [%s] 를 [%s] 로 깎았다" % (nm, cf_wtb._bare(nm)))
    for nm, want in strip:
        expect(errs, cf_common.norm_account(nm) == want, "norm_account(%s) = %s (기대 %s)"
               % (nm, cf_common.norm_account(nm), want))
        expect(errs, cf_wtb._bare(nm) == want, "cf_wtb._bare(%s) = %s (기대 %s)" % (nm, cf_wtb._bare(nm), want))
    expect(errs, not hasattr(cf_wtb, "PREFIX"), "cf_wtb 에 따로 둔 접두 정규식(PREFIX)이 남아 있다")
    return errs


def f10_non_numeric_cells():
    errs = []
    import cf_common
    for raw, want in (("(-)755,780,000", -755780000.0), ("△1,200", -1200.0), ("(3,000)", -3000.0), ("-", 0.0),
                      ("1,234-", -1234.0), ("−5", -5.0), ("#REF!", None), ("미정", None)):
        got = cf_common.parse_num(raw)
        expect(errs, got == want, "parse_num(%r) = %r (기대 %r)" % (raw, got, want))
    for raw, name, col in (("(-)755,780,000", "대손충당금(매출채권)", 3), ("#REF!", "대손충당금(매출채권)", 3),
                           ("미정", "예수부가가치세", 2)):
        d = setup()
        wtb_edit(d, lambda ws, wp: setattr(ws.cell(row_of(ws, name), col), "value", raw))
        rc, out = run(d)
        expect(errs, rc == 2, "잔액 칸 글자 %r 를 받고 종료코드 %d 다 (기대 2)" % (raw, rc))
        expect(errs, "WBS!" in out, "잔액 칸 글자 %r 의 셀 위치를 알려 주지 않았다" % raw)
    return errs


def f11_source_messages():
    errs = []
    d = tmpdir()
    b5 = [(x[0], None, 1002, None, 900) if x[0] in ("자산총계", "보통예금") else x for x in BAL]
    rc, out = run_wtb(d, make_fs(d, b5, PL))
    expect(errs, rc == 1, "원본 재무제표가 2 어긋나는데 종료코드가 %d 다 (기대 1)" % rc)
    expect(errs, "원본 재무제표 자체가 대차가 안 맞는다" in out, "원본 자체의 불일치라고 말하지 않았다")
    d = tmpdir()
    b6 = [("부채총계", None, 250, None, 300) if x[0] == "부채총계" else x for x in BAL]
    rc, out = run_wtb(d, make_fs(d, b6, PL))
    expect(errs, "원본 재무제표 자체가 대차가 안 맞는다" not in out,
           "명세는 맞고 원본 합계 한 줄만 틀린데 원본 대차 불일치라고 했다")
    expect(errs, "부채총계" in out or "합계" in out, "어느 합계가 다른지 말하지 않았다")
    return errs


def f12_entity_and_dates():
    errs = []
    d = tmpdir()
    rc, out = run_wtb(d, make_fs(d, BAL, PL))
    expect(errs, rc == 0, "기본 가상 재무제표가 통과하지 못했다 (rc=%d)" % rc)
    if rc == 0:
        meta = load(d, "map.json")["meta"]
        expect(errs, meta.get("entity") == "(주)가람테크", "회사명을 [%s] 로 읽었다" % meta.get("entity"))
        expect(errs, str(meta.get("cur_end"))[:10] == "2026-12-31", "기준일을 [%s] 로 읽었다" % meta.get("cur_end"))
    return errs


def f13_inventory_roll():
    errs = []
    d = tmpdir()
    pl = [("Ⅰ. 매출액", None, 1000), ("제품매출", 1000, None), ("Ⅱ. 매출원가", None, 600), ("제품매출원가", None, 600),
          ("기초제품재고액", 100, None), ("당기제품제조원가", 700, None), ("기말제품재고액", 200, None),
          ("Ⅲ. 판매비와관리비", None, 300), ("급여", 300, None), ("Ⅹ. 당기순이익", None, 100)]
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "재무상태표"
    ws.append(["재 무 상 태 표"])
    ws.append([TITLE])
    ws.append(["과      목", "제 5(당)기", None, "제 4(전)기", None])
    ws.append([None, "금액", None, "금액", None])
    for r in BAL:
        ws.append(list(r))
    w2 = wb.create_sheet("손익계산서")
    w2.append(["과      목", "제 5(당)기", None])
    w2.append([None, "금액", None])
    for r in pl:
        w2.append(list(r))
    fs = os.path.join(d, "fs.xlsx")
    wb.save(fs)
    rc, out = run_wtb(d, fs)
    expect(errs, rc == 0, "재고 증감 내역이 있는 손익계산서가 통과하지 못했다 (rc=%d)" % rc)
    if rc == 0:
        names = [k.replace(" ", "") for k in wtb_rows(d, "WPL")]
        for nm in ("기초제품재고액", "당기제품제조원가", "기말제품재고액"):
            expect(errs, nm not in names, "재고 증감 내역 [%s] 가 손익 명세에 남았다" % nm)
        expect(errs, "제품매출원가" in names, "제품매출원가 줄이 없다: %s" % names)
    return errs


def _app_xml(path):
    with zipfile.ZipFile(path) as z:
        return z.read("docProps/app.xml").decode("utf-8", "replace") if "docProps/app.xml" in z.namelist() else ""


def f14_docprops():
    errs = []
    d = setup(journal=True)
    rc, out = run(d, basis="kifrs1118", extra=("--notes",))
    expect(errs, rc == 0, "한빛코어 예제가 통과하지 못했다 (rc=%d)" % rc)
    if rc == 0:
        expect(errs, "penpyxl" not in _app_xml(os.path.join(d, "out.xlsx")), "산출 엑셀 문서 속성에 작성 도구 이름이 남았다")
    d2 = tmpdir()
    rc, out = run_wtb(d2, make_fs(d2, BAL, PL))
    if rc == 0:
        expect(errs, "penpyxl" not in _app_xml(os.path.join(d2, "wtb.xlsx")), "만든 정산표 문서 속성에 작성 도구 이름이 남았다")
    return errs


def _sheet_cells(path, sheet):
    from openpyxl import load_workbook
    ws = load_workbook(path)[sheet]
    return ws, [(r, str(ws.cell(r, 2).value)) for r in range(1, ws.max_row + 1) if ws.cell(r, 2).value is not None]


def f15_f16_1118_sheet():
    errs = []
    import cf_common
    d = setup(journal=True)
    rc, out = run(d, basis="kifrs1118", extra=("--notes",))
    expect(errs, rc == 0, "한빛코어 제1118호 실행이 통과하지 못했다 (rc=%d)" % rc)
    if rc:
        return errs
    p = os.path.join(d, "out.xlsx")
    ws18, c18 = _sheet_cells(p, "공시용(CF)_1118")
    wsn, cn = _sheet_cells(p, "CF주석_1118")
    cat = [v for _, v in c18 + cn if "범주]" in v]
    expect(errs, cat, "범주 줄을 찾지 못했다")
    for v in cat:
        expect(errs, not v.strip().startswith(("(+)", "(-)", "(±)")), "줄 이름에 부호가 겹쳐 있다: %s" % v.strip())
    for nm, cells in (("공시용(CF)_1118", c18), ("CF주석_1118", cn)):
        expect(errs, any(v.strip() == cf_common.WC_LINE for _, v in cells),
               "%s 에 운전자본 줄 이름 [%s] 가 없다" % (nm, cf_common.WC_LINE))
    # 전기 키인 칸 (주석 (1) 표의 D 열) 은 0 이 아니라 빈칸
    keyin = cf_common.COLOR.get("keyin", "FFF2CC")
    zeros = [r for r, v in cn if wsn.cell(r, 4).value == 0
             and str(wsn.cell(r, 4).fill.fgColor.rgb or "").endswith(keyin)]
    filled = [r for r, v in cn if str(wsn.cell(r, 4).fill.fgColor.rgb or "").endswith(keyin)]
    expect(errs, filled, "주석에서 전기 키인 칸을 찾지 못했다")
    expect(errs, not zeros, "주석의 전기 키인 칸에 0 이 들어 있다 (행 %s)" % zeros[:5])
    expect(errs, any(v.startswith("당기 ") and "~" in v for _, v in cn), "주석 머리에 당기 기간 줄이 없다")
    # F16 원문으로 확인하지 못한 개정 문단 번호
    everything = " ".join(v for _, v in cn + c18) + " ".join(
        str(wsn.cell(r, c).value or "") for r in range(1, wsn.max_row + 1) for c in range(3, 8))
    for bad in ("34A", "33A", "34B", "문단 18⑵·20)") :
        if bad == "문단 18⑵·20)":
            expect(errs, "개정 제1007호 문단 18" not in everything, "개정 제1007호 문단 18⑵·20 을 확인 없이 적었다")
        else:
            expect(errs, bad not in everything, "원문으로 확인하지 못한 문단 번호 %s 가 산출물에 있다" % bad)
    expect(errs, "개정 문단 번호 확인 필요" in everything, "「개정 문단 번호 확인 필요」 표시가 없다")
    for f in ("cf_notes.py", os.path.join("ch", "01_기준과_정책.md")):
        with open(os.path.join(KIT, f), encoding="utf-8") as fp:
            s = fp.read()
        for bad in ("34A", "33A", "34B", "BC54"):
            expect(errs, bad not in s, "%s 에 확인하지 못한 문단 번호 %s 가 남아 있다" % (f, bad))
    return errs


def f17_openpyxl_missing():
    errs = []
    d = setup()
    shadow = tmpdir()
    with open(os.path.join(shadow, "openpyxl.py"), "w", encoding="utf-8") as fp:
        fp.write("raise ImportError('시험: openpyxl 없음')\n")
    env = dict(ENV, PYTHONPATH=shadow)
    rc, out = run(d, env=env)
    expect(errs, rc != 0 and "설치.py" in out and "Traceback" not in out,
           "cf_run: openpyxl 이 없을 때 설치.py 안내가 없다 (rc=%d)" % rc)
    fs = make_fs(d, BAL, PL)
    cmd = [sys.executable, "-B", os.path.join(KIT, "cf_wtb.py"), "--fs", fs, "--out", os.path.join(d, "w.xlsx"),
           "--map", os.path.join(d, "m.json")]
    p = subprocess.run(cmd, cwd=d, env=env, capture_output=True)
    out = p.stdout.decode("utf-8", "replace") + p.stderr.decode("utf-8", "replace")
    expect(errs, p.returncode == 2 and "설치.py" in out and "Traceback" not in out,
           "cf_wtb: openpyxl 이 없을 때 설치.py 안내가 없다 (rc=%d)" % p.returncode)
    return errs


CASES = [
    ("F01 예금성 이름 자산은 현금 여부를 묻는다", f01_deposit_name),
    ("F02 사전에 없는 계정을 기본값으로 닫지 않는다", f02_fallback_default),
    ("F03 활동 분류 사전 점검·혼합 계정 대사·분류 미검증 줄", f03_classification),
    ("F04 --gate mark 종료코드", f04_gate_mark),
    ("F05 차감 계정 내역 열 공란", f05_contra_blank_inner),
    ("F06 수식으로 된 결손금 무리 머리", f06_deficit_formula_header),
    ("F07 들여쓰기 계층", f07_indent_hierarchy),
    ("F08 양수로 적은 당기순손실", f08_loss_label),
    ("F09 접두 번호 정리 공유 (I·V·X 계정명 보존)", f09_shared_prefix),
    ("F10 잔액 칸의 숫자가 아닌 글자", f10_non_numeric_cells),
    ("F11 원본 불일치 안내 구분", f11_source_messages),
    ("F12 제목 줄 회사명·기준일", f12_entity_and_dates),
    ("F13 재고 증감 내역", f13_inventory_roll),
    ("F14 문서 속성의 작성 도구 표기", f14_docprops),
    ("F15·F16 제1118호 줄 이름·전기 칸·문단 표기", f15_f16_1118_sheet),
    ("F17 openpyxl 없을 때 안내", f17_openpyxl_missing),
]


def main():
    bad = 0
    try:
        for name, fn in CASES:
            try:
                errs = fn()
            except Exception as e:                      # 시험 자체가 깨진 것도 불일치로 센다
                errs = ["시험 실행 오류: %s: %s" % (type(e).__name__, e)]
            bad += 1 if errs else 0
            print("%s  %s" % ("일치  " if not errs else "불일치", name))
            for e in errs:
                print("        " + e)
    finally:
        for d in TMPS:
            shutil.rmtree(d, ignore_errors=True)
    print("사례 %d건, 불일치 %d건" % (len(CASES), bad))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
