"""cf_wtb.py (재무제표 -> 정산표) 시험. 가상 재무제표를 만들어 소계·계산 행이 빠지고 대차·총계가
맞는지 본다.

    python tests/wtb_cases.py         종료코드 0 = 전부 기대대로
"""
import json
import os
import subprocess
import sys
import tempfile

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KIT = os.path.join(ROOT, "dist", "cashflow-reader", "skills", "cashflow", "kit")


def fs_calc_rows(path):
    """손익계산서에 매출총이익·영업이익·법인세비용차감전순이익 같은 계산 행이 있는 꼴."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "재무상태표"
    for r in [("가상 회사",), ("계정과목", "당기말 2026-12-31", "전기말 2025-12-31"),
              ("자산",), ("현금", 240, 100), ("매출채권", 180, 200), ("자산총계", 420, 300),
              ("부채",), ("미지급법인세", 30, 10), ("부채총계", 30, 10),
              ("자본",), ("자본금", 200, 200), ("이익잉여금", 190, 90), ("자본총계", 390, 290)]:
        ws.append(r)
    w2 = wb.create_sheet("손익계산서")
    for r in [("계정과목", "당기"), ("매출액", 500), ("매출원가", 300), ("매출총이익", 200),
              ("판매비와관리비", 70), ("영업이익", 130), ("법인세비용차감전순이익", 130), ("법인세비용", 30),
              ("당기순이익", 100)]:
        w2.append(r)
    wb.save(path)


def fs_groups(path):
    """번호 붙은 무리 소계(Ⅰ. 유동자산 …), 하위 계정이 하나인 무리, 「제 5(당) 기」 머리글."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "재무상태표"
    for r in [("가상 회사",), ("과목", "제 5(당) 기", "제 4(전) 기"), ("자산",),
              ("Ⅰ. 유동자산", 300, 200), ("현금및현금성자산", 100, 50), ("매출채권", 200, 150),
              ("Ⅱ. 비유동자산", 500, 500), ("유형자산", 500, 500), ("자산총계", 800, 700),
              ("부채",), ("Ⅰ. 유동부채", 300, 300), ("단기차입금", 300, 300), ("부채총계", 300, 300),
              ("자본",), ("Ⅰ. 자본금", 100, 100), ("보통주자본금", 100, 100),
              ("Ⅱ. 이익잉여금", 400, 300), ("미처분이익잉여금", 400, 300), ("자본총계", 500, 400),
              ("부채와자본총계", 800, 700)]:
        ws.append(r)
    w2 = wb.create_sheet("손익계산서")
    for r in [("과목", "제 5(당) 기"), ("매출액", 1000), ("매출원가", 600), ("매출총이익", 400),
              ("판매비와관리비", 300), ("영업이익", 100), ("당기순이익", 100)]:
        w2.append(r)
    wb.save(path)


def fs_shifted_cols(path):
    """재무상태표는 C·D·E열, 손익계산서는 B·C열 (실습자료 02 와 같은 꼴). 재무상태표 열만 직접 준다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "재무상태표"
    for r in [("가상 회사",), ("구분", "공시계정", "계정과목", "당반기말 2026-06-30", "전기말 2025-12-31"),
              ("자산",), (None, "현금및현금성자산", "현금", 240, 100), (None, "매출채권", "외상매출금", 180, 200),
              ("자산총계", None, None, 420, 300),
              ("부채",), (None, "미지급법인세", "미지급법인세", 30, 10), ("부채총계", None, None, 30, 10),
              ("자본",), (None, "자본금", "보통주자본금", 200, 200), (None, "이익잉여금", "이월이익잉여금", 190, 90),
              ("자본총계", None, None, 390, 290)]:
        ws.append(r)
    w2 = wb.create_sheet("손익계산서")
    for r in [("공시계정", "계정과목", "당반기"), ("매출액", None, None), (None, "제품매출", 500),
              ("매출원가", None, None), (None, "제품매출원가", 300), ("판매비와관리비", None, None),
              (None, "급여", 70), ("법인세비용", None, None), (None, "법인세비용", 30), ("당기순이익", None, 100)]:
        w2.append(r)
    wb.save(path)



def fs_dart_xbrl_blank_hdr(path):
    """DART XBRL 표준 서식처럼 좌상단 과목 머리글이 빈칸이고 '제 26 기 반기말 / 제 25 기말'만 있는 꼴."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "재무상태표"
    for r in [("재무상태표",), (None, "제 26 기 반기말", "제 25 기말"),
              ("자산",), ("현금및현금성자산", 240, 100), ("매출채권", 180, 200), ("자산총계", 420, 300),
              ("부채",), ("미지급법인세", 30, 10), ("부채총계", 30, 10),
              ("자본",), ("자본금", 200, 200), ("이익잉여금", 190, 90), ("자본총계", 390, 290)]:
        ws.append(r)
    w2 = wb.create_sheet("손익계산서")
    for r in [("손익계산서",), (None, "제 26 기 반기", "제 25 기 반기"),
              ("매출액", 500, 400), ("매출원가", 300, 250), ("매출총이익", 200, 150),
              ("판매비와관리비", 70, 50), ("영업이익", 130, 100), ("법인세비용", 30, 20), ("당기순이익", 100, 80)]:
        w2.append(r)
    wb.save(path)


def fs_audit_working_after_col(path):
    """감사 워킹 재무제표처럼 '2026.12_수정전 | 차변 | 대변 | 2026.12_수정후 | FY 2025' 열이 나란히 있을 때 수정후를 선택하는지 검증."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "재무상태표"
    for r in [("2026.12.31 현재",), (None, "2026.12_수정전", "차변", "대변", "2026.12_수정후", "FY 2025"),
              ("자산",), ("현금및현금성자산", 200, 40, 0, 240, 100), ("매출채권", 180, 0, 0, 180, 200), ("자산총계", 380, 40, 0, 420, 300),
              ("부채",), ("미지급법인세", 30, 0, 0, 30, 10), ("부채총계", 30, 0, 0, 30, 10),
              ("자본",), ("자본금", 200, 0, 0, 200, 200), ("이익잉여금", 150, 0, 40, 190, 90), ("자본총계", 350, 0, 40, 390, 290)]:
        ws.append(r)
    w2 = wb.create_sheet("손익계산서")
    for r in [(None, "2026.12_수정전", "차변", "대변", "2026.12_수정후", "FY 2025"),
              ("매출액", 460, 0, 40, 500, 400), ("매출원가", 300, 0, 0, 300, 250), ("매출총이익", 160, 0, 40, 200, 150),
              ("판매비와관리비", 70, 0, 0, 70, 50), ("영업이익", 90, 0, 40, 130, 100), ("법인세비용", 30, 0, 0, 30, 20),
              ("당기순이익", 60, 0, 40, 100, 80)]:
        w2.append(r)
    wb.save(path)



def fs_account_adj_and_quarter_cum(path):
    """'계정과목 | 당기_수정전 | 차변 | 대변 | 당기_수정후 | 전기'(BS) + 빈 과목칸 '제 26 기 반기 3개월 | 제 26 기 반기 누적'(PL) 동시 검증."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "재무상태표"
    for r in [("재무상태표",), ("계정과목", "당기_수정전", "차변", "대변", "당기_수정후", "전기"),
              ("자산",), ("현금및현금성자산", 200, 40, 0, 240, 100), ("매출채권", 180, 0, 0, 180, 200), ("자산총계", 380, 40, 0, 420, 300),
              ("부채",), ("미지급법인세", 30, 0, 0, 30, 10), ("부채총계", 30, 0, 0, 30, 10),
              ("자본",), ("자본금", 200, 0, 0, 200, 200), ("이익잉여금", 150, 0, 40, 190, 90), ("자본총계", 350, 0, 40, 390, 290)]:
        ws.append(r)
    w2 = wb.create_sheet("손익계산서")
    for r in [("반기 손익계산서 (2026.01.01~2026.06.30)",),
              (None, "제 26 기 반기 3개월", "제 26 기 반기 누적", "제 25 기 반기 3개월", "제 25 기 반기 누적"),
              ("매출액", 210, 500, 180, 400), ("매출원가", 130, 300, 110, 250), ("매출총이익", 80, 200, 70, 150),
              ("판매비와관리비", 30, 70, 20, 50), ("영업이익", 50, 130, 50, 100), ("법인세비용", 10, 30, 10, 20),
              ("당기순이익", 40, 100, 40, 80)]:
        w2.append(r)
    wb.save(path)




def fs_douzone_and_xbrl(path):
    """더존 양식과 XBRL 표기 복합 사례:
    (1) 더존 2열(내역열+본열) 자간 띄어쓰기 + 양수 대손충당금·감가상각누계액_기계 + 양수 결손금 + 타시트 수식 참조,
    (2) 반기순손실(△ 표기) 및 당기순이익 아래 기타포괄손익·기본주당손익 절단 검증."""
    wb = openpyxl.Workbook()
    src = wb.create_sheet("시산표")
    src["D10"] = 100
    ws = wb.active
    ws.title = "재무상태표"
    for r in [
        ("회사명 : (주)가상제조",),
        ("과      목", "제 20(당)기", None, "제 19(전)기", None),
        (None, "금  액", None, "금  액", None),
        ("자      산",),
        ("Ⅰ. 유 동 자 산", None, 280, None, 200),
        ("(1) 당 좌 자 산", None, 230, None, 150),
        ("현         금", None, "='시산표'!D10", None, 60),
        ("외 상 매 출 금", 150, None, 100, None),
        ("대 손 충 당 금", 20, 130, 10, 90),
        ("(2) 재 고 자 산", None, 50, None, 50),
        ("제         품", None, 50, None, 50),
        ("Ⅱ. 비 유 동 자 산", None, 220, None, 250),
        ("기 계 장 치", 500, None, 500, None),
        ("감가상각누계액_기계", 280, 220, 250, 250),
        ("자 산 총 계", None, 500, None, 450),
        ("부      채",),
        ("Ⅰ. 유 동 부 채", None, 200, None, 100),
        ("외 상 매 입 금", None, 200, None, 100),
        ("부 채 총 계", None, 200, None, 100),
        ("자      본",),
        ("Ⅰ. 자  본  금", None, 400, None, 400),
        ("보 통 주 자 본 금", None, 400, None, 400),
        ("Ⅱ. 결  손  금", None, 100, None, 50),
        ("미 처 리 결 손 금", None, 100, None, 50),
        ("(반기순손실 : △50)", None, None, None, None),
        ("자 본 총 계", None, 300, None, 350),
    ]:
        ws.append(r)
    # Give cached value to formula cell when opened data_only=True by saving value directly or testing pure values:
    ws["C7"] = 100
    w2 = wb.create_sheet("포괄손익계산서")
    for r in [
        ("과      목", "제 20(당)기", None),
        ("Ⅰ. 매 출 액", None, 1000),
        ("제 품 매 출", 1000, None),
        ("Ⅱ. 매 출 원 가", None, 700),
        ("제 품 매 출 원 가", 700, None),
        ("Ⅲ. 매 출 총 이 익", None, 300),
        ("Ⅳ. 판매비와관리비", None, 350),
        ("급         여", 350, None),
        ("Ⅴ. 영 업 손 실", None, "△50"),
        ("Ⅵ. 반 기 순 손 실", None, "△50"),
        ("Ⅶ. 기타포괄손익", None, 20),
        ("해외사업환산손익", 20, None),
        ("Ⅷ. 총포괄손익", None, "△30"),
        ("기본주당손실", None, "△500"),
    ]:
        w2.append(r)
    wb.save(path)


CASES = [
    ("손익계산서 계산 행", fs_calc_rows, ["매출총이익", "영업이익", "법인세비용차감전순이익"], 5),
    ("번호 붙은 무리 소계·(당)(전) 머리글", fs_groups, ["Ⅰ. 유동자산", "Ⅱ. 비유동자산", "Ⅰ. 유동부채",
                                                    "Ⅰ. 자본금", "Ⅱ. 이익잉여금"], 6),
    ("두 시트의 열 위치가 다름 (--col-* 는 재무상태표만)", fs_shifted_cols, [], 5,
     ["--col-account", "3", "--col-cur", "4", "--col-pri", "5"], 5),
    ("DART XBRL 빈 과목 머리글 + 제N기/제N-1기", fs_dart_xbrl_blank_hdr, ["매출총이익", "영업이익"], 5, [], 5),
    ("감사 워킹 수정전/차변/대변/수정후/전년도 열에서 수정후 선택", fs_audit_working_after_col, ["매출총이익", "영업이익"], 5, [], 5),
    ("계정과목+당기_수정후 우선 및 분기 3개월/누적 중 누적 우선", fs_account_adj_and_quarter_cum, ["매출총이익", "영업이익"], 5, [], 5),
    ("더존 2열 자간공백·감가상각누계액_기계·결손금·△반기순손실·OCI절단", fs_douzone_and_xbrl, ["Ⅰ. 유 동 자 산", "(1) 당 좌 자 산", "Ⅲ. 매 출 총 이 익"], 9, [], 4),
]


def main():
    bad = 0
    for case in CASES:
        name, make, must_drop, n_bs = case[:4]
        extra = case[4] if len(case) > 4 else []
        n_pl = case[5] if len(case) > 5 else None
        tmp = tempfile.mkdtemp(prefix="cf_wtb_")
        fs = os.path.join(tmp, "fs.xlsx")
        make(fs)
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
        p = subprocess.run([sys.executable, os.path.join(KIT, "cf_wtb.py"), "--fs", fs,
                            "--out", os.path.join(tmp, "w.xlsx"), "--map", os.path.join(tmp, "m.json")] + extra,
                           capture_output=True, env=env)
        out = p.stdout.decode("utf-8", "replace")
        errs = []
        if p.returncode != 0:
            errs.append("종료코드 %d" % p.returncode)
        for d in must_drop:
            if d not in out.split("뺀 것")[-1].split("\n")[0]:
                errs.append("소계로 빼지 않았다: %s" % d)
        if "대차 검증 전기말 0 · 당기말 0  OK" not in out:
            errs.append("대차 검증이 OK 가 아니다")
        if p.returncode == 0:
            m = json.load(open(os.path.join(tmp, "m.json"), encoding="utf-8"))
            nb = m["wtb_bs"]["last_row"] - m["wtb_bs"]["first_row"] + 1
            if nb != n_bs:
                errs.append("재무상태표 명세행 %d개 (기대 %d)" % (nb, n_bs))
            npl = m["wtb_pl"]["last_row"] - m["wtb_pl"]["first_row"] + 1
            if n_pl is not None and npl != n_pl:
                errs.append("손익계산서 명세행 %d개 (기대 %d)" % (npl, n_pl))
        print(("일치    " if not errs else "불일치  ") + name)
        for e in errs:
            print("    " + e)
        bad += 1 if errs else 0
    print("사례 %d건, 불일치 %d건" % (len(CASES), bad))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
