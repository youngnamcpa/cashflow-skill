"""시험 사례 T1 생성기 — 일반기업회계기준, 한빛코어와 계정명이 다른 가상 회사, 분개장 포함.

    python tests/cases/make_T1.py        -> tests/cases/T1_일반기업_계정명상이/ 에 파일을 다시 만든다

실재하는 회사·거래처와 관계없는 가상 자료다. 거래처는 「거래처A」처럼 기호로만 쓴다.

정답(case.json 의 expected)은 정산표 배분과 **다른 경로**로 낸다. 현금 계정이 움직인 전표마다
활동을 붙여 두고(아래 TX 의 act), 그 현금 금액을 활동별로 더한다. 배분(cf_alloc.json)은
사람이 간접법으로 따로 적은 것이라, 둘이 같으면 배분과 키트가 함께 맞는 것이다.
"""
import json
import os
from collections import OrderedDict, defaultdict

import openpyxl
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "T1_일반기업_계정명상이")
ENTITY = "가상 T1 주식회사"
NOTE = "이 자료는 키트 시험용으로 만든 가상의 회사입니다. 실재하는 회사·거래처와 관계없습니다."
M = 1000000  # 백만원 단위로 적고 원으로 바꾼다

# 계정: (코드, 이름, 구분, 표시계정, 정산표 구역)  구역: asset/liability/equity/pl
ACCOUNTS = [
    (101, "현금", "자산", "현금및현금성자산", "asset"),
    (102, "보통예금", "자산", "현금및현금성자산", "asset"),
    (108, "외상매출금", "자산", "매출채권", "asset"),
    (109, "대손충당금(외상매출금)", "자산", "매출채권", "asset"),
    (110, "받을어음", "자산", "매출채권", "asset"),
    (114, "단기대여금", "자산", "단기대여금", "asset"),
    (120, "미수금", "자산", "미수금", "asset"),
    (133, "선급비용", "자산", "선급비용", "asset"),
    (146, "상품", "자산", "재고자산", "asset"),
    (212, "비품", "자산", "유형자산", "asset"),
    (213, "감가상각누계액(비품)", "자산", "유형자산", "asset"),
    (208, "차량운반구", "자산", "유형자산", "asset"),
    (209, "감가상각누계액(차량운반구)", "자산", "유형자산", "asset"),
    (240, "소프트웨어", "자산", "무형자산", "asset"),
    (962, "임차보증금", "자산", "보증금", "asset"),
    (251, "외상매입금", "부채", "매입채무", "liability"),
    (252, "지급어음", "부채", "매입채무", "liability"),
    (253, "미지급금", "부채", "미지급금", "liability"),
    (262, "미지급비용", "부채", "미지급비용", "liability"),
    (254, "예수금", "부채", "예수금", "liability"),
    (261, "미지급법인세", "부채", "당기법인세부채", "liability"),
    (260, "단기차입금", "부채", "단기차입금", "liability"),
    (264, "유동성장기부채", "부채", "유동성장기부채", "liability"),
    (293, "장기차입금", "부채", "장기차입금", "liability"),
    (295, "퇴직급여충당부채", "부채", "퇴직급여충당부채", "liability"),
    (331, "자본금", "자본", "자본금", "equity"),
    (341, "주식발행초과금", "자본", "자본잉여금", "equity"),
    (375, "이월이익잉여금", "자본", "이익잉여금", "equity"),
    (401, "상품매출", "수익", "매출액", "pl"),
    (901, "이자수익", "수익", "영업외수익", "pl"),
    (914, "유형자산처분이익", "수익", "영업외수익", "pl"),
    (451, "상품매출원가", "비용", "매출원가", "pl"),
    (801, "급여", "비용", "판매비와관리비", "pl"),
    (806, "퇴직급여", "비용", "판매비와관리비", "pl"),
    (819, "지급임차료", "비용", "판매비와관리비", "pl"),
    (830, "소모품비", "비용", "판매비와관리비", "pl"),
    (815, "수도광열비", "비용", "판매비와관리비", "pl"),
    (818, "감가상각비", "비용", "판매비와관리비", "pl"),
    (840, "무형자산상각비", "비용", "판매비와관리비", "pl"),
    (835, "대손상각비", "비용", "판매비와관리비", "pl"),
    (951, "이자비용", "비용", "영업외비용", "pl"),
    (998, "법인세비용", "비용", "법인세비용", "pl"),
]
NAME = {a[1]: a for a in ACCOUNTS}
CASH = {"현금", "보통예금"}
DEBIT_NATURE = {"자산", "비용"}

# 전기말 잔액 (자연 부호: 자산은 차변 +, 반대계정은 음수, 부채·자본은 대변 +)
OPEN = OrderedDict([
    ("현금", 2), ("보통예금", 148), ("외상매출금", 120), ("대손충당금(외상매출금)", -2.4),
    ("받을어음", 30), ("단기대여금", 20), ("미수금", 6), ("선급비용", 4), ("상품", 80),
    ("비품", 50), ("감가상각누계액(비품)", -20), ("차량운반구", 40),
    ("감가상각누계액(차량운반구)", -16), ("소프트웨어", 9), ("임차보증금", 30),
    ("외상매입금", 70), ("지급어음", 15), ("미지급금", 12), ("미지급비용", 6), ("예수금", 3),
    ("미지급법인세", 7), ("단기차입금", 60), ("유동성장기부채", 30), ("장기차입금", 100),
    ("퇴직급여충당부채", 25), ("자본금", 100), ("주식발행초과금", 20), ("이월이익잉여금", 52.6),
])
# 전기말 거래처별 (명세서) — 미지급금·미지급비용·미수금
OPEN_SUB = {
    "미지급금": [("거래처B", 8, "법인카드 대금"), ("거래처C", 4, "비품 구입 잔금 (설비)")],
    "미지급비용": [("은행A", 2.5, "차입금 미지급이자"), ("거래처D", 3.5, "수도광열비 미지급")],
    "미수금": [("거래처E", 6, "상품 판매 관련 미수")],
}

# 전표: (일자, 적요, 활동(현금 전표만), [(계정, 차변, 대변, 거래처)])
TX = [
    ("2026-03-31", "상품매출 (외상)", None, [("외상매출금", 600, 0, "거래처F"), ("상품매출", 0, 600, "거래처F")]),
    ("2026-04-10", "받을어음 수취", None, [("받을어음", 50, 0, "거래처F"), ("외상매출금", 0, 50, "거래처F")]),
    ("2026-06-30", "외상매출금 회수", "영업", [("보통예금", 520, 0, "거래처F"), ("외상매출금", 0, 520, "거래처F")]),
    ("2026-07-15", "받을어음 결제", "영업", [("보통예금", 55, 0, "거래처F"), ("받을어음", 0, 55, "거래처F")]),
    ("2026-08-31", "매출채권 대손 확정 (제각)", None, [("대손충당금(외상매출금)", 1, 0, "거래처G"), ("외상매출금", 0, 1, "거래처G")]),
    ("2026-12-31", "대손충당금 설정", None, [("대손상각비", 3, 0, None), ("대손충당금(외상매출금)", 0, 3, None)]),
    ("2026-02-28", "상품 매입 (외상)", None, [("상품", 380, 0, "거래처H"), ("외상매입금", 0, 380, "거래처H")]),
    ("2026-06-30", "외상매입금 지급", "영업", [("외상매입금", 350, 0, "거래처H"), ("보통예금", 0, 350, "거래처H")]),
    ("2026-07-31", "지급어음 발행", None, [("외상매입금", 20, 0, "거래처H"), ("지급어음", 0, 20, "거래처H")]),
    ("2026-09-30", "지급어음 결제", "영업", [("지급어음", 25, 0, "거래처H"), ("보통예금", 0, 25, "거래처H")]),
    ("2026-12-31", "상품매출원가 대체", None, [("상품매출원가", 370, 0, None), ("상품", 0, 370, None)]),
    ("2026-12-25", "급여 지급", "영업", [("급여", 90, 0, None), ("보통예금", 0, 84, None), ("예수금", 0, 6, None)]),
    ("2026-12-10", "원천세 납부", "영업", [("예수금", 7, 0, "세무서"), ("보통예금", 0, 7, "세무서")]),
    ("2026-01-05", "임차료 선지급", "영업", [("선급비용", 6, 0, "거래처I"), ("보통예금", 0, 6, "거래처I")]),
    ("2026-12-31", "임차료 기간 경과분", None, [("지급임차료", 7, 0, "거래처I"), ("선급비용", 0, 7, "거래처I")]),
    ("2026-11-30", "소모품 구입 (법인카드)", None, [("소모품비", 15, 0, "거래처B"), ("미지급금", 0, 15, "거래처B")]),
    ("2026-12-15", "법인카드 대금 결제", "영업", [("미지급금", 17, 0, "거래처B"), ("보통예금", 0, 17, "거래처B")]),
    ("2026-05-20", "비품 취득", "투자", [("비품", 30, 0, "거래처C"), ("보통예금", 0, 25, "거래처C"), ("미지급금", 0, 5, "거래처C")]),
    ("2026-01-20", "전기 비품 잔금 지급", "투자", [("미지급금", 4, 0, "거래처C"), ("보통예금", 0, 4, "거래처C")]),
    ("2026-06-15", "차량 처분", "투자", [("보통예금", 10, 0, "거래처J"), ("감가상각누계액(차량운반구)", 12, 0, "거래처J"),
                                      ("차량운반구", 0, 20, "거래처J"), ("유형자산처분이익", 0, 2, "거래처J")]),
    ("2026-12-31", "감가상각", None, [("감가상각비", 14, 0, None), ("감가상각누계액(비품)", 0, 8, None),
                                    ("감가상각누계액(차량운반구)", 0, 6, None)]),
    ("2026-12-31", "소프트웨어 상각", None, [("무형자산상각비", 3, 0, None), ("소프트웨어", 0, 3, None)]),
    ("2026-04-01", "소프트웨어 취득", "투자", [("소프트웨어", 6, 0, "거래처K"), ("보통예금", 0, 6, "거래처K")]),
    ("2026-02-01", "단기대여금 대여", "투자", [("단기대여금", 10, 0, "거래처L"), ("보통예금", 0, 10, "거래처L")]),
    ("2026-10-01", "단기대여금 회수", "투자", [("보통예금", 15, 0, "거래처L"), ("단기대여금", 0, 15, "거래처L")]),
    ("2026-12-31", "예금이자 수령", "영업", [("보통예금", 1.2, 0, "은행A"), ("이자수익", 0, 1.2, "은행A")]),
    ("2026-12-20", "차입금 이자 발생", None, [("이자비용", 9, 0, "은행A"), ("미지급비용", 0, 9, "은행A")]),
    ("2026-12-28", "차입금 이자 지급", "영업", [("미지급비용", 10, 0, "은행A"), ("보통예금", 0, 10, "은행A")]),
    ("2026-12-31", "수도광열비 미지급", None, [("수도광열비", 4, 0, "거래처D"), ("미지급비용", 0, 4, "거래처D")]),
    ("2026-06-30", "수도광열비 지급", "영업", [("미지급비용", 3, 0, "거래처D"), ("보통예금", 0, 3, "거래처D")]),
    ("2026-03-02", "단기차입금 차입", "재무", [("보통예금", 80, 0, "은행A"), ("단기차입금", 0, 80, "은행A")]),
    ("2026-09-01", "단기차입금 상환", "재무", [("단기차입금", 50, 0, "은행A"), ("보통예금", 0, 50, "은행A")]),
    ("2026-04-15", "장기차입금 차입", "재무", [("보통예금", 40, 0, "은행M"), ("장기차입금", 0, 40, "은행M")]),
    ("2026-12-31", "장기차입금 유동성 대체", None, [("장기차입금", 35, 0, "은행M"), ("유동성장기부채", 0, 35, "은행M")]),
    ("2026-06-30", "유동성장기부채 상환", "재무", [("유동성장기부채", 30, 0, "은행M"), ("보통예금", 0, 30, "은행M")]),
    ("2026-05-02", "유상증자", "재무", [("보통예금", 30, 0, None), ("자본금", 0, 20, None), ("주식발행초과금", 0, 10, None)]),
    ("2026-12-31", "퇴직급여 설정", None, [("퇴직급여", 12, 0, None), ("퇴직급여충당부채", 0, 12, None)]),
    ("2026-08-10", "퇴직금 지급", "영업", [("퇴직급여충당부채", 8, 0, None), ("보통예금", 0, 8, None)]),
    ("2026-03-31", "전기 법인세 납부", "영업", [("미지급법인세", 7, 0, "세무서"), ("보통예금", 0, 7, "세무서")]),
    ("2026-12-31", "당기 법인세 추산", None, [("법인세비용", 9, 0, "세무서"), ("미지급법인세", 0, 9, "세무서")]),
    ("2026-03-28", "배당금 지급", "재무", [("이월이익잉여금", 5, 0, None), ("보통예금", 0, 5, None)]),
    ("2026-07-01", "시재 보충", "현금간", [("현금", 1, 0, None), ("보통예금", 0, 1, None)]),
    ("2026-11-01", "임차보증금 추가 납입", "투자", [("임차보증금", 10, 0, "거래처I"), ("보통예금", 0, 10, "거래처I")]),
]


def won(x):
    return int(round(x * M))


def build():
    os.makedirs(OUT, exist_ok=True)
    bal = defaultdict(float)
    for k, v in OPEN.items():
        bal[k] = v
    pl = defaultdict(float)
    sub = {k: defaultdict(float) for k in OPEN_SUB}
    for k, rows in OPEN_SUB.items():
        for who, amt, _ in rows:
            sub[k][who] += amt
    act_cash = defaultdict(float)
    for d, memo, act, lines in TX:
        dr = sum(x[1] for x in lines)
        cr = sum(x[2] for x in lines)
        assert abs(dr - cr) < 1e-9, memo
        cash = 0.0
        for acc, dv, cv, who in lines:
            kind = NAME[acc][2]
            sign = 1 if kind in DEBIT_NATURE else -1
            if NAME[acc][4] == "pl":
                pl[acc] += (dv - cv) * sign
            elif acc == "이월이익잉여금" or NAME[acc][4] != "pl":
                bal[acc] += (dv - cv) * sign
            if acc in CASH:
                cash += dv - cv
            if acc in sub and who:
                sub[acc][who] += (dv - cv) * sign
        if act and act != "현금간":
            act_cash[act] += cash
        elif act is None:
            assert abs(cash) < 1e-9, "현금이 움직였는데 활동이 없다: " + memo
    ni = sum(v for k, v in pl.items() if NAME[k][2] == "수익") - \
        sum(v for k, v in pl.items() if NAME[k][2] == "비용")
    bal["이월이익잉여금"] += ni
    # 대차
    a = sum(bal[k] for k in OPEN if NAME[k][2] == "자산")
    le = sum(bal[k] for k in OPEN if NAME[k][2] in ("부채", "자본"))
    assert abs(a - le) < 1e-6, (a, le)
    cash0 = sum(OPEN[k] for k in CASH)
    cash1 = sum(bal[k] for k in CASH)
    tot = sum(act_cash.values())
    assert abs(tot - (cash1 - cash0)) < 1e-6, (tot, cash1 - cash0)
    return bal, pl, ni, sub, act_cash, cash0, cash1


def head(ws, row):
    for c in ws[row]:
        c.font = Font(bold=True)


def write_wtb(bal, pl, ni):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "WBS"
    ws.append(["계정과목", "전기말 2025-12-31", "당기말 2026-12-31"])
    head(ws, 1)
    ws.append(["현금및현금성자산 소계", won(sum(OPEN[k] for k in CASH)), won(sum(bal[k] for k in CASH))])
    rows = {}
    for sec in ("asset", "liability", "equity"):
        rows[sec] = ws.max_row + 1
        for code, name, kind, disp, s in ACCOUNTS:
            if s == sec:
                ws.append([name, won(OPEN[name]), won(bal[name])])
    last_bs = ws.max_row
    w2 = wb.create_sheet("WPL")
    w2.append(["계정과목", "당기"])
    head(w2, 1)
    for code, name, kind, disp, s in ACCOUNTS:
        if s == "pl":
            w2.append([name, won(pl[name])])
    w2.append(["당기순이익", won(ni)])
    last_pl = w2.max_row
    wb.save(os.path.join(OUT, "정산표.xlsx"))
    return rows, last_bs, last_pl


def write_journal():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "분개장"
    ws.append(["분개장"])
    ws.append(["%s · 2026.01.01 ~ 2026.12.31 · 단위 원 · 전표 %d건" % (ENTITY, len(TX))])
    ws.append([NOTE])
    ws.append([])
    ws.append(["전표번호", "전표일자", "전표구분", "계정코드", "계정과목", "차변", "대변", "거래처", "적요"])
    order = sorted(range(len(TX)), key=lambda i: (TX[i][0], i))
    for n, i in enumerate(order, 1):
        d, memo, act, lines = TX[i]
        kind = "입금" if act and any(l[0] in CASH and l[1] for l in lines) else ("출금" if act else "대체")
        for acc, dv, cv, who in lines:
            ws.append(["2026%05d" % n, d, kind, NAME[acc][0], acc, won(dv) if dv else None,
                       won(cv) if cv else None, who, memo])
    t = wb.create_sheet("계정과목표")
    t.append(["계정과목표 — 분개장의 계정코드와 재무제표 표시계정"])
    t.append([NOTE])
    t.append([])
    t.append(["계정코드", "계정과목", "구분", "재무제표 표시계정"])
    for code, name, kind, disp, s in ACCOUNTS:
        t.append([code, name, kind, disp])
    o = wb.create_sheet("전기이월")
    o.append(["전기이월 — 전기말 잔액 (단위 원, 반대계정은 음수)"])
    o.append([NOTE])
    o.append([])
    o.append(["계정코드", "계정과목", "구분", "전기말 잔액"])
    for name, v in OPEN.items():
        o.append([NAME[name][0], name, NAME[name][2], won(v)])
    wb.save(os.path.join(OUT, "분개장.xlsx"))


def write_schedule():
    wb = openpyxl.Workbook()
    first = True
    for acc, rows in OPEN_SUB.items():
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = acc
        ws.append(["계정별 잔액명세서 — %s" % acc])
        ws.append(["%s · 2025-12-31 현재 (단위: 원)" % ENTITY])
        ws.append([NOTE])
        ws.append([])
        ws.append(["계정과목", "거래처 / 내역", "금액", "비고"])
        for i, (who, amt, memo) in enumerate(rows):
            ws.append([acc if i == 0 else None, who, won(amt), memo])
        ws.append([None, "%s 소계" % acc, won(sum(r[1] for r in rows)), None])
    wb.save(os.path.join(OUT, "전기말명세서.xlsx"))


def write_map(rows, last_bs, last_pl):
    cmap = OrderedDict([
        ("source_file", "정산표.xlsx"),
        ("meta", OrderedDict([("entity", ENTITY), ("cur_end", "2026-12-31"), ("pri_end", "2025-12-31"),
                              ("cur_period_label", "제5기 2026.01.01 ~ 2026.12.31"),
                              ("pri_period_label", "제4기 2025.01.01 ~ 2025.12.31"),
                              ("gaap", "kgaap")])),
        ("wtb_bs", OrderedDict([("sheet", "WBS"), ("first_row", 3), ("last_row", last_bs),
                                ("col_account", 1), ("col_cur", 3), ("col_pri", 2),
                                ("cash_subtotal_row", 2),
                                ("section_rows", {"asset": rows["asset"], "liability": rows["liability"],
                                                  "equity": rows["equity"]})])),
        ("wtb_pl", OrderedDict([("sheet", "WPL"), ("first_row", 2), ("last_row", last_pl),
                                ("col_account", 1), ("col_cur", 2), ("net_income_account", "당기순이익")])),
        ("journal", OrderedDict([("file", "분개장.xlsx"), ("schedule", "전기말명세서.xlsx"), ("gate", "fail")])),
    ])
    json.dump(cmap, open(os.path.join(OUT, "cf_map.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def main():
    bal, pl, ni, sub, act_cash, cash0, cash1 = build()
    rows, last_bs, last_pl = write_wtb(bal, pl, ni)
    write_journal()
    write_schedule()
    write_map(rows, last_bs, last_pl)
    exp = OrderedDict([("영업", won(act_cash["영업"])), ("투자", won(act_cash["투자"])),
                       ("재무", won(act_cash["재무"])), ("기초", won(cash0)), ("기말", won(cash1))])
    case = OrderedDict([
        ("name", "T1 일반기업회계기준 — 계정명이 다른 가상 회사 (분개장 포함)"),
        ("note", "정답은 현금 전표마다 붙인 활동을 더한 값이다(make_T1.py). 배분은 cf_alloc.json 에 사람이 간접법으로 따로 적었다. "
                 "이자 수취는 영업(일반기업 문단 2.61), 이자 지급과 법인세도 영업(문단 2.62), 배당금 지급은 재무(문단 2.71), 전기 취득 비품의 미지급금 당기 지급은 투자(문단 2.68, KICPA-2022-25)로 둔다. 당기순이익 %s" % format(won(ni), ",")),
        ("map", "cf_map.json"), ("allocs", ["cf_alloc.json"]), ("basis", "kgaap"),
        ("expected", exp),
        ("expected_journal", OrderedDict([(k, exp[k]) for k in ("영업", "투자", "재무")])),
        ("enabled", True),
    ])
    json.dump(case, open(os.path.join(OUT, "case.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("당기순이익", format(won(ni), ","))
    print("기말 잔액 (백만원)")
    for k in OPEN:
        print("  %-24s %10.1f -> %10.1f" % (k, OPEN[k], bal[k]))
    print("손익 (백만원)", {k: round(v, 1) for k, v in pl.items()})
    print("거래처별 기말 (백만원)", {k: dict(v) for k, v in sub.items()})
    print("정답", dict(exp))


if __name__ == "__main__":
    main()
