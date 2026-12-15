# -*- coding: utf-8 -*-
"""현금 계정 원장에서 상대계정별 실제 현금 유출입을 뽑는다.

왜 필요한가
    계정별 항등식도 손익 대사도 못 잡는 분류 오류가 있다. 손익을 안 건드리고
    계정 성격도 안 어기면서 **현금을 활동 사이에서만 옮기는** 경우다. 매입채무
    지급을 재무활동으로 내나 영업으로 내나 합계는 같고 대차도 맞는다.

    현금 원장은 배분과 완전히 다른 원천이다. 분개장에서 현금이 실제로 어느 계정을
    상대로 움직였는지 뽑아 놓으면, 투자·재무로 낸 금액이 진짜 그 계정에서 나갔는지
    대조할 수 있다.

무엇을 뽑는가
    전표마다 현금 계정의 증감을 보고, 그 전표의 상대계정에 현금을 귀속시킨다.
    전표는 대차가 맞으므로 상대계정 귀속액의 합은 언제나 현금 증감과 같다.

        Dr 비품 8,050,219 / Cr 보통예금 8,050,219
          -> 비품에 귀속되는 현금 = -8,050,219 (유출)

    한 전표에 현금과 무관한 대체분개가 섞여 있으면 개별 귀속이 흐려진다. 합계는
    그대로 맞는다. 그런 전표는 `mixed` 로 세어 알린다.

실행
    python cf_cash_ledger.py --map cf_map.json --out cash_ledger.json

cf_map.json 에 아래를 넣는다. 열 번호는 0 부터 센다.

    "journal": {
      "file": "분개장.xlsx",
      "sheet": "Sheet1",
      "first_row": 2,
      "col_account": 4, "col_debit": 5, "col_credit": 6,
      "col_voucher": [0, 1],
      "cash_accounts": ["현금", "보통예금", "당좌예금"]
    }

    cash_accounts 는 **그 회사 원장에 실제로 쓰인 현금 계정 이름**이다. 부분일치로
    찾는다. 여기 넣은 것이 현금흐름표의 현금및현금성자산과 같아야 한다.
"""
from __future__ import unicode_literals

import argparse
import io
import json
import os
import re
import sys
import warnings
from collections import OrderedDict

warnings.filterwarnings("ignore")

enc = (getattr(sys.stdout, "encoding", "") or "").lower().replace("-", "")
if enc != "utf8":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def num(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[,\s]", "", str(v))
    if not s or s in ("-", "."):
        return 0.0
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        n = float(s)
    except ValueError:
        return 0.0
    return -n if neg else n


def norm(v):
    return "".join(str(v or "").split())


def read_journal(spec, base_dir):
    from openpyxl import load_workbook
    path = spec["file"]
    if not os.path.isabs(path):
        path = os.path.join(base_dir, path)
    if not os.path.exists(path):
        raise SystemExit("분개장을 찾지 못했다: %s" % path)
    if os.path.splitext(path)[1].lower() == ".xls":
        raise SystemExit("xls 는 못 읽는다. Excel 에서 xlsx 로 저장한 뒤 다시 한다: %s"
                         % path)
    wb = load_workbook(path, read_only=True, data_only=True)
    sh = spec.get("sheet") or wb.sheetnames[0]
    if sh not in wb.sheetnames:
        raise SystemExit("분개장에 '%s' 시트가 없다. 있는 시트: %s"
                         % (sh, ", ".join(wb.sheetnames[:8])))
    ws = wb[sh]
    ca, cd, cc = spec["col_account"], spec["col_debit"], spec["col_credit"]
    cv = spec.get("col_voucher") or [0]
    if isinstance(cv, int):
        cv = [cv]
    first = spec.get("first_row", 2)
    vouchers, order = {}, []
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if i < first:
            continue
        if len(row) <= max([ca, cd, cc] + list(cv)):
            continue
        acc = norm(row[ca])
        if not acc:
            continue
        key = "|".join(str(row[c])[:12] for c in cv)
        if key not in vouchers:
            vouchers[key] = []
            order.append(key)
        vouchers[key].append((acc, num(row[cd]), num(row[cc])))
    return [(k, vouchers[k]) for k in order]


def build(spec, base_dir):
    cash_names = [norm(x) for x in (spec.get("cash_accounts") or []) if norm(x)]
    if not cash_names:
        raise SystemExit("cf_map.json 의 journal.cash_accounts 가 비어 있다")

    def is_cash(acc):
        return any(c in acc for c in cash_names)

    by_acc = OrderedDict()
    stat = {"vouchers": 0, "cash_vouchers": 0, "mixed": 0,
            "cash_delta": 0.0, "attributed": 0.0, "unattributed": 0.0}
    for key, lines in read_journal(spec, base_dir):
        stat["vouchers"] += 1
        cash = sum(d - c for a, d, c in lines if is_cash(a))
        if abs(cash) < 0.5:
            continue
        stat["cash_vouchers"] += 1
        stat["cash_delta"] += cash
        others = [(a, d - c) for a, d, c in lines if not is_cash(a)]
        tot = sum(abs(x[1]) for x in others)
        if tot < 0.5:
            stat["unattributed"] += cash
            continue
        # 대차가 맞으므로 상대계정 (차-대) 합계 = -현금증감. 부호를 뒤집어 귀속한다.
        if abs(sum(x[1] for x in others) + cash) > 0.5:
            stat["mixed"] += 1
        for a, amt in others:
            by_acc[a] = by_acc.get(a, 0.0) - amt
            stat["attributed"] -= amt
    rows = [{"account": a, "cash": v} for a, v in by_acc.items()
            if abs(v) >= 0.5]
    rows.sort(key=lambda x: -abs(x["cash"]))
    return rows, stat


def main():
    ap = argparse.ArgumentParser(description="현금 원장에서 상대계정별 현금을 뽑는다")
    ap.add_argument("--map", required=True, help="cf_map.json")
    ap.add_argument("--out", help="결과 JSON. 없으면 화면에만")
    ap.add_argument("--work", help="cf_work.json 에 cash_ledger 로 넣는다")
    ap.add_argument("--top", type=int, default=25, help="화면에 보여줄 줄 수")
    a = ap.parse_args()

    with io.open(a.map, encoding="utf-8") as f:
        cmap = json.load(f)
    spec = cmap.get("journal")
    if not spec:
        sys.stdout.write(
            "cf_map.json 에 journal 블록이 없다. 이 파일 맨 위 설명을 보고 넣는다.\n"
            "분개장이 없으면 이 검사는 건너뛴다. 나머지는 그대로 돈다\n")
        return 2
    rows, stat = build(spec, os.path.dirname(os.path.abspath(a.map)))

    sys.stdout.write(
        "전표 %d개 중 현금이 움직인 것 %d개\n"
        "현금 증감 합계 %s / 상대계정 귀속 합계 %s\n"
        % (stat["vouchers"], stat["cash_vouchers"],
           "{:,.0f}".format(stat["cash_delta"]),
           "{:,.0f}".format(stat["attributed"])))
    if stat["mixed"]:
        sys.stdout.write("현금과 무관한 대체가 섞인 전표 %d개. 개별 귀속이 흐릴 수 "
                         "있다 (합계는 맞는다)\n" % stat["mixed"])
    if abs(stat["unattributed"]) > 0.5:
        sys.stdout.write("상대계정을 못 찾은 현금 %s. 현금 계정끼리의 대체다\n"
                         % "{:,.0f}".format(stat["unattributed"]))
    sys.stdout.write("\n상대계정별 실제 현금 (상위 %d)\n" % a.top)
    for r in rows[:a.top]:
        sys.stdout.write("  %-28s %18s\n"
                         % (r["account"][:28], "{:,.0f}".format(r["cash"])))

    if a.out:
        with io.open(a.out, "w", encoding="utf-8") as f:
            json.dump({"stat": stat, "rows": rows}, f, ensure_ascii=False, indent=1)
        sys.stdout.write("\nJSON: %s\n" % a.out)
    if a.work:
        with io.open(a.work, encoding="utf-8") as f:
            doc = json.load(f)
        doc["cash_ledger"] = rows
        with io.open(a.work, "w", encoding="utf-8") as f:
            json.dump(doc, f, ensure_ascii=False, indent=1)
        sys.stdout.write("작업파일에 cash_ledger 를 넣었다: %s\n" % a.work)
    return 0


if __name__ == "__main__":
    sys.exit(main())
