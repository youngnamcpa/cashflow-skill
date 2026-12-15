"""키트 함수 단위 시험. 결함을 재현했던 입력을 그대로 옮겨, 고친 동작이 유지되는지 본다.

    python tests/kit_units.py         종료코드 0 = 전부 기대대로

  1. 상환전환우선주  「상환전환우선주의 발행」이 '상환' 글자 때문에 유출로 읽히지 않는다 (전기 양식 대조)
  2. 제1007호 44C    재무활동 부채 변동표에 당기 현금 없이 유동성 대체만 있은 장기차입금·유동성장기부채가
                     들어가고, 영업 부채(미지급금·장기미지급금)는 같은 「유동성 대체」 태그여도 빠진다
  3. 전기 공시 시트  「주석」 번호 열을 금액으로 읽지 않는다
  4. 손익 대사 안내  같은 손익을 괄호 없이 다른 이름으로 나눠 태그하면, 대응 없는 태그의 합이 차이와
                     같다고 짚고 괄호 태그를 권한다 (독자 실행 시뮬레이션에서 두 번 밟은 곳)
"""
import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KIT = os.path.join(ROOT, "dist", "cashflow-reader", "skills", "cashflow", "kit")
sys.path.insert(0, os.path.join(KIT, "engine"))
sys.path.insert(0, KIT)


def case_rcps():
    import dart_cf
    lines = [{"account_nm": "재무활동현금흐름", "activity": "FIN", "frmtrm": 1},
             {"account_nm": "상환전환우선주의 발행", "activity": "FIN", "frmtrm": 500},
             {"account_nm": "단기차입금의 상환", "activity": "FIN", "frmtrm": -100}]
    lines = dart_cf.tag_blocks(lines)
    work = {"allocations": [
        {"account": "상환전환우선주부채", "group": "FIN_IN", "tag": "상환전환우선주의 발행", "amount": 1000},
        {"account": "상환전환우선주부채", "group": "FIN_OUT", "tag": "상환전환우선주의 상환", "amount": -200},
        {"account": "단기차입금", "group": "FIN_OUT", "tag": "단기차입금의 상환", "amount": -300}]}
    rows, left = dart_cf.map_current(lines, work)
    got = {r["line"]: (tuple(r["groups"]), r["amount"]) for r in rows}
    errs = []
    if got.get("상환전환우선주의 발행") != (("FIN_IN",), 1000.0):
        errs.append("상환전환우선주의 발행 -> %s (기대 FIN_IN 1,000)" % (got.get("상환전환우선주의 발행"),))
    if got.get("단기차입금의 상환") != (("FIN_OUT",), -300.0):
        errs.append("단기차입금의 상환 -> %s (기대 FIN_OUT -300)" % (got.get("단기차입금의 상환"),))
    if dict(left) != {"FIN_OUT | 상환전환우선주의 상환 | 상환전환우선주부채": -200.0}:
        errs.append("자리 없는 배분이 다르다: %s" % dict(left))
    return errs


def case_44c():
    import cf_notes
    doc = {"meta": {"pri_end": "2025-12-31"},
           "accounts": [{"account": "단기차입금", "side": "liability", "pri": 100, "cur": 150},
                        {"account": "장기차입금", "side": "liability", "pri": 300, "cur": 200},
                        {"account": "유동성장기부채", "side": "liability", "pri": 0, "cur": 100},
                        {"account": "장기미지급금", "side": "liability", "pri": 80, "cur": 30},
                        {"account": "미지급금", "side": "liability", "pri": 40, "cur": 90}],
           "allocations": [
               {"account": "단기차입금", "group": "FIN_IN", "tag": "단기차입금의 차입", "amount": 50},
               {"account": "장기차입금", "group": "NC_DR", "tag": "유동성 대체", "amount": -100},
               {"account": "유동성장기부채", "group": "NC_CR", "tag": "유동성 대체", "amount": 100},
               {"account": "장기미지급금", "group": "NC_DR", "tag": "유동성 대체", "amount": -50},
               {"account": "미지급금", "group": "NC_CR", "tag": "유동성 대체", "amount": 50}],
           "inputs": {"회계정책": {"이자의 지급": "영업"}}}
    c = cf_notes.compute(doc, "kifrs")
    got = {r["name"]: (r["pri"], r["cash"], r["current"], r["other"], r["cur"]) for r in c["rows44"]}
    want = {"단기차입금": (100.0, 50.0, 0.0, 0.0, 150.0),
            "장기차입금": (300.0, 0.0, -100.0, 0.0, 200.0),
            "유동성장기부채": (0.0, 0.0, 100.0, 0.0, 100.0)}
    errs = []
    if got != want:
        errs.append("부채 변동표 행이 다르다\n      산출 %s\n      기대 %s" % (got, want))
    return errs


def case_prior_note_col():
    import dart_cf
    from openpyxl import Workbook
    tmp = tempfile.mkdtemp(prefix="cf_unit_")
    path = os.path.join(tmp, "prior.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "CF"
    for r in [("과목", "주석", "제20기"), ("영업활동현금흐름", None, 1000), ("당기순이익", None, 800),
              ("당기순이익조정을 위한 가감", 29, 300), ("영업활동으로 인한 자산·부채의 변동", None, -100),
              ("투자활동현금흐름", None, -500), ("유형자산의 취득", 12, -500), ("재무활동현금흐름", None, 0),
              ("기초 현금및현금성자산", 5, 100), ("기말 현금및현금성자산", 5, 600)]:
        ws.append(r)
    wb.save(path)
    got = {l["account_nm"]: l["frmtrm"] for l in dart_cf.lines_from_sheet(path, "CF")}
    errs = []
    for k, v in (("당기순이익조정을 위한 가감", 300.0), ("유형자산의 취득", -500.0),
                 ("기초 현금및현금성자산", 100.0), ("기말 현금및현금성자산", 600.0)):
        if got.get(k) != v:
            errs.append("%s = %s (기대 %s, 주석 번호를 금액으로 읽었나)" % (k, got.get(k), v))
    return errs


def case_pl_split_hint():
    import cf_verify
    doc = {"pl": [{"tag": "감가상각비", "amount": 415000000,
                   "accounts": ["감가상각비", "유휴자산감가상각비", "감가상각비(제조원가)"]}]}
    allocs = [{"account": "감가상각누계액(건물)", "group": "EXP", "tag": "감가상각비", "amount": 31200000},
              {"account": "감가상각누계액(기계장치)", "group": "EXP", "tag": "제조원가감가상각비", "amount": 302400000},
              {"account": "감가상각누계액(기계장치)", "group": "EXP", "tag": "유휴설비상각", "amount": 81400000}]
    res = cf_verify.Result()
    cf_verify.pl_reconcile(allocs, doc, res)
    text = "\n".join(str(x) for x in res.errors)
    errs = []
    if "괄호를 붙여" not in text or "제조원가감가상각비" not in text:
        errs.append("괄호 태그 안내가 없다: %s" % text[:200])
    return errs


CASES = [("상환전환우선주 발행 방향", case_rcps),
         ("제1007호 44C 부채 변동표 대상", case_44c),
         ("전기 공시 시트의 주석 열", case_prior_note_col),
         ("손익 대사: 괄호 없는 분할 태그 안내", case_pl_split_hint)]


def main():
    bad = 0
    for name, fn in CASES:
        try:
            errs = fn()
        except Exception as e:  # 시험이 죽으면 그것도 불일치다
            errs = ["예외: %r" % (e,)]
        print(("일치    " if not errs else "불일치  ") + name)
        for e in errs:
            print("    " + e)
        bad += 1 if errs else 0
    print("사례 %d건, 불일치 %d건" % (len(CASES), bad))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
