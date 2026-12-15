# -*- coding: utf-8 -*-
"""표시 양식을 먼저 고정하고, 다 만든 뒤 그 양식과 대조한다.

왜 앞에서 해야 하는가
    현금흐름표는 숫자를 맞추는 일이 반이고, **어느 줄에 쓰느냐**가 나머지 반이다.
    줄을 정하는 것은 회계정책이라 원장에 안 나온다. 전기 공시에만 있다.
    (제1007호 31: 이자·배당의 분류는 매 기간 일관되게 적용한다)

    앞에서 양식을 안 잡으면 다 만든 뒤에야 어긋난 것을 안다. 그때는 이미 배분을
    그 구조로 짜 놓은 뒤라 되돌리는 값이 크다.

무엇을 잡아 주는가

    이름 대조로 모든 줄을 맞출 수는 없다. 회사는 여러 계정을 한 줄로 묶고(평가이익
    +평가손실 -> '관련손익') 우리는 계정 단위로 태그를 단다. 그래서 **갈리는 자리
    두 곳만** 본다. 나머지는 양식 전문을 나란히 찍어 사람이 읽게 한다.

    [1] 직접법으로 따로 세우는 줄
        이자수취·이자지급·배당금수취·배당금지급·법인세. 닫힌 목록이라 이름을
        맞추려 들지 말고 갈래로 접어 견준다. 회계정책이므로 매 기간 같아야 한다
        (제1007호 31).

    [2] 처분손익을 '조정'에 세웠는가
        **제일 중요하다.** 처분손익을 조정에 세울지는 그 자산이 어느 활동에
        있느냐로 갈리는데(제1007호 20(b)), 이걸 틀려도 영업활동 합계는 맞는다.
        조정과 자산 증감이 서로 상쇄되기 때문이다. 손익계산서 대사도 '조정에
        세운' 쪽이 통과하므로 검증기를 믿다가 틀린 표시를 확정할 수 있다.
        양식 대조만이 잡는다.

    예: 금융업처럼 대출채권·FVPL·관계기업투자를 영업자산으로 보는 회사는 그
    자산들의 **처분**손익을 조정하지 않고 자산 증감에 그대로 둔다. 반면
    유형자산(투자활동)의 처분손실은 조정한다. 같은 '처분손실'인데 갈린다.

쓰는 법

    양식 만들기 — 상장사는 DART 에서
        python cf_form.py --corp-code <8자리 고유번호> --year 2026 --fs OFS \
                          --out 기준양식.json

    양식 만들기 — 회사 시트에서 (비상장·직전 분기 양식)
        python cf_form.py --sheet-file 정산표.xlsx --sheet "공시용CF" \
                          --col-label 1 --col-amount 3 --out 기준양식.json

    대조하기 (배분을 끝낸 뒤)
        python cf_form.py --form 기준양식.json --work cf_work.json

    분기 양식은 연간에서 바뀔 수 있다. 예: 분기에는 미수수익 증감을 이자수취에
    흡수했다가 연간 공시에서 따로 세우기도 한다. **분기를 기준으로 잡았으면
    연간 공시가 나온 뒤 반드시 다시 대조한다.**

종료코드
    0 대조 통과 / 1 차이 있음 / 2 입력 오류
"""
from __future__ import unicode_literals

import argparse
import io
import json
import os
import re
import sys


def _utf8_stdout():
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
W = sys.stdout.write

#: 활동 소계·합계 줄. 이름 전체가 이것과 같거나 이것으로 끝나면 대조 대상이 아니다.
#: 부분일치로 걸러내면 '감가상각비에 대한 조정' 같은 명세행까지 사라진다
TOTALS_EXACT = ("영업활동현금흐름", "투자활동현금흐름", "재무활동현금흐름",
                "영업에서창출된현금흐름", "현금의증가", "현금및현금성자산의순증가감소",
                "기초현금및현금성자산", "기말현금및현금성자산", "현금및현금성자산",
                "당기순이익손실", "당기순이익조정을위한가감합계", "당기순이익조정을위한가감",
                "영업활동으로인한자산부채의변동", "투자활동으로부터의현금유입",
                "투자활동으로부터의현금유출", "재무활동순현금흐름",
                "현금및현금성자산에대한환율변동효과", "영업활동으로인한자산·부채의변동")
#: 직접법으로 따로 세우는 줄. 조정 목록이 아니라 별도 표시다
DIRECT = ("이자수취", "이자지급", "배당금수취", "배당금지급", "법인세환급납부",
          "법인세납부", "법인세의납부", "이자의수취", "이자의지급", "배당금의수취")
#: 조정(가감) 항목으로 보는 이름의 실마리
ADJ_HINT = ("이익", "손실", "상각", "급여", "충당", "손상", "환입", "평가", "처분",
            "이자", "배당", "법인세", "지분법", "전입", "손익")
#: 이름 끝에 붙는 군더더기. 회사마다 다르게 쓴다
TAIL = ("에대한조정", "에대한가감", "으로인한현금유입", "으로인한현금유출",
        "으로인한현금의유입", "으로인한현금의유출", "에대한", "관련손익", "관련")


def norm(s):
    return re.sub(r"[\s()·ㆍ,.\-_/]", "", str(s or "")).lower()


def core(s):
    """비교용으로 이름을 깎는다. 조사와 군더더기를 뗀다.

    '이자의 수취' 와 '이자수취', '감가상각비에 대한 조정' 과 '감가상각비' 를
    같은 줄로 보게 하려는 것이다.
    """
    n = norm(s)
    for t in TAIL:
        n = n.replace(norm(t), "")
    n = re.sub(r"(의|을|를|이|가)(?=[가-힣])", "", n)     # 조사
    return n.strip()


def is_total(name):
    n = norm(name)
    return any(n == norm(t) for t in TOTALS_EXACT)


def direct_key(name):
    """직접법 줄을 다섯 갈래 중 하나로 접는다.

    회사마다 '이자수취 / 이자의 수취 / 이자수입', '법인세환급(납부) / 법인세의
    납부' 처럼 다르게 쓴다. 닫힌 목록이니 이름을 맞추려 들지 말고 갈래로 접는다.
    """
    n = norm(name)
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


def is_direct(name):
    return direct_key(name) is not None


def looks_adjustment(name):
    if is_total(name) or is_direct(name):
        return False
    n = norm(name)
    return any(norm(h) in n for h in ADJ_HINT)


# ─────────────────────────────────────────────────────── 양식 만들기

def form_from_dart(corp_code, year, fs, reprt, key):
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import dart_cf as D
    j = D.call_json("fnlttSinglAcntAll.json", key, corp_code=corp_code,
                    bsns_year=str(year), reprt_code=reprt, fs_div=fs)
    rows = [r for r in (j.get("list") or []) if r.get("sj_div") == "CF"]
    if not rows:
        raise SystemExit("DART 에 현금흐름표가 없다 (status %s %s). 사업연도·fs 를 본다"
                         % (j.get("status"), j.get("message")))
    lines = []
    for r in rows:
        nm = (r.get("account_nm") or "").strip()
        if not nm:
            continue
        lines.append({"name": nm,
                      "당기": r.get("thstrm_amount", ""),
                      "전기": r.get("frmtrm_amount", "")})
    return {"출처": "DART fnlttSinglAcntAll corp_code=%s year=%s %s"
                    % (corp_code, year, fs),
            "기간": rows[0].get("thstrm_nm", ""), "lines": lines}


def form_from_sheet(path, sheet, col_label, col_amount):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    if sheet not in wb.sheetnames:
        raise SystemExit("시트가 없다: %s  (있는 것: %s)"
                         % (sheet, ", ".join(wb.sheetnames)))
    ws = wb[sheet]
    lines = []
    for r in range(1, ws.max_row + 1):
        nm = ws.cell(r, col_label).value
        if not isinstance(nm, str) or not nm.strip():
            continue
        v = ws.cell(r, col_amount).value
        lines.append({"name": nm.strip(),
                      "당기": ("%s" % v) if isinstance(v, (int, float)) else "",
                      "전기": ""})
    if not lines:
        raise SystemExit("시트에서 줄을 하나도 못 읽었다. col-label 을 본다")
    return {"출처": "%s!%s (label=%d, amount=%d)"
                    % (os.path.basename(path), sheet, col_label, col_amount),
            "기간": "", "lines": lines}


# ─────────────────────────────────────────────────────── 대조

def compare(form, work):
    ours_all, ours_adj = {}, {}
    for x in work.get("allocations", []):
        g, tag = x.get("group"), (x.get("tag") or "").strip()
        if not tag or g in ("NC_DR", "NC_CR", "MERGE", "ADJ", "NI"):
            continue
        ours_all.setdefault(core(tag), tag)
        if g in ("REV", "EXP"):
            ours_adj.setdefault(core(tag), tag)

    ref_all, ref_adj = {}, {}
    for ln in form.get("lines", []):
        nm = ln["name"]
        if is_total(nm):
            continue
        # 당기 금액이 0 인 줄은 그 회사 양식에 자리만 있는 것이다. 없다고 나무라지 않는다
        amt = str(ln.get("당기") or "").replace(",", "").strip()
        if amt in ("", "0", "-0"):
            continue
        ref_all.setdefault(core(nm), nm)
        if looks_adjustment(nm):
            ref_adj.setdefault(core(nm), nm)

    def match(a, bset):
        """깎은 이름이 같거나 한쪽이 다른 쪽을 담고 있으면 같은 줄로 본다.

        회사는 여러 계정을 한 줄로 묶기도 한다(평가이익+평가손실 -> '관련손익').
        그래서 담고 있기만 해도 맞은 것으로 본다.
        """
        if a in bset:
            return True
        return any(a in b or b in a for b in bset if len(b) > 3 and len(a) > 3)

    # ── 검사 1. 직접법으로 따로 세우는 줄. 닫힌 목록이라 이름 대조가 잘 듣는다
    ref_dir = [ln["name"] for ln in form.get("lines", [])
               if is_direct(ln["name"])
               and str(ln.get("당기") or "").replace(",", "").strip()
               not in ("", "0", "-0")]
    # 산출물 쪽은 기준서 이름으로 접어 보여 준다 (배당의 수취·이자수취(영업) -> 배당금의 수취·이자의 수취).
    # 비교는 어차피 접은 갈래로 한다
    canon = {"이자수취": "이자의 수취", "이자지급": "이자의 지급", "배당금수취": "배당금의 수취",
             "배당금지급": "배당금의 지급", "법인세": "법인세의 납부"}
    ours_dir = sorted({canon.get(direct_key(t), t) for t in
                       ((x.get("tag") or "").strip() for x in work.get("allocations", [])
                        if x.get("group") == "DIR" and x.get("tag"))})
    ref_keys = {direct_key(n) for n in ref_dir}
    our_keys = {direct_key(t) for t in ours_dir}
    dir_miss = [n for n in ref_dir if direct_key(n) not in our_keys]
    dir_extra = [t for t in ours_dir if direct_key(t) not in ref_keys]

    # ── 검사 2. 처분손익을 조정에 세웠는가. 제1007호 20(b) 가 갈리는 자리다
    def disposal(names):
        return sorted({n for n in names if "처분" in norm(n)})
    ref_disp = disposal(ref_adj.values())
    ours_disp = disposal(ours_adj.values())
    disp_extra = [t for t in ours_disp
                  if not match(core(t), {core(n) for n in ref_disp})]

    return ref_dir, ours_dir, dir_miss, dir_extra, ref_disp, ours_disp, disp_extra


def main():
    ap = argparse.ArgumentParser(description="표시 양식을 고정하고 대조한다")
    ap.add_argument("--corp-code"); ap.add_argument("--year")
    ap.add_argument("--fs", default="OFS", choices=["OFS", "CFS"])
    ap.add_argument("--reprt", default="11011")
    ap.add_argument("--key-file")
    ap.add_argument("--sheet-file"); ap.add_argument("--sheet")
    ap.add_argument("--col-label", type=int, default=1)
    ap.add_argument("--col-amount", type=int, default=3)
    ap.add_argument("--out", help="만든 양식을 저장할 JSON 경로")
    ap.add_argument("--form", help="대조에 쓸 양식 JSON")
    ap.add_argument("--work", help="cf_run.py 가 만든 cf_work.json")
    a = ap.parse_args()

    form = None
    if a.corp_code and a.year:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import dart_cf as D
        got = D.find_key(None, a.key_file)
        form = form_from_dart(a.corp_code, a.year, a.fs, a.reprt,
                              got[0] if isinstance(got, tuple) else got)
    elif a.sheet_file and a.sheet:
        form = form_from_sheet(a.sheet_file, a.sheet, a.col_label, a.col_amount)
    elif a.form:
        with io.open(a.form, encoding="utf-8") as f:
            form = json.load(f)
    else:
        raise SystemExit("양식을 어디서 가져올지 준다 "
                         "(--corp-code/--year, --sheet-file/--sheet, --form)")

    if a.out:
        with io.open(a.out, "w", encoding="utf-8") as f:
            json.dump(form, f, ensure_ascii=False, indent=1)
        W("양식 저장: %s  (%d줄, 출처 %s)\n"
          % (a.out, len(form["lines"]), form.get("출처", "")))
        for ln in form["lines"]:
            W("   %-46s %20s\n" % (ln["name"][:46], ln.get("당기", "")))
        if not a.work:
            return 0

    if not a.work:
        return 0
    if not os.path.exists(a.work):
        raise SystemExit("cf_work.json 이 없다: %s" % a.work)
    with io.open(a.work, encoding="utf-8") as f:
        work = json.load(f)

    (ref_dir, ours_dir, dir_miss, dir_extra,
     ref_disp, ours_disp, disp_extra) = compare(form, work)
    W("\n표시 양식 대조   기준: %s\n" % form.get("출처", ""))
    W("=" * 78 + "\n")
    W("\n이름 대조로 다 가릴 수는 없다. 회사는 여러 계정을 한 줄로 묶고 산출물은\n"
      "계정 단위로 태그를 단다. 그래서 **갈리는 자리 두 곳만** 본다.\n")
    bad = 0

    W("\n[1] 직접법으로 따로 세우는 항목 (회계정책. 제1007호 31 은 일관성을 요구한다)\n")
    W("    양식 : %s\n" % (", ".join(ref_dir) or "(없음)"))
    W("    산출물 : %s\n" % (", ".join(ours_dir) or "(없음)"))
    if dir_miss:
        bad += len(dir_miss)
        W("    !! 양식에 있는데 산출물에 없는 항목: %s\n" % ", ".join(dir_miss))
        W("       그 줄을 DIR 로 세우고 direct_checks 로 산출액을 대사한다\n")
    if dir_extra:
        bad += len(dir_extra)
        W("    !! 산출물에만 있는 줄: %s\n" % ", ".join(dir_extra))
        W("       회사가 별도 표시하지 않는 것을 세웠다. 전기 공시를 다시 본다\n")
    if not dir_miss and not dir_extra:
        W("    -> 같다\n")

    W("\n[2] 처분손익을 '조정'에 세웠는가  (제1007호 20(b) 가 갈리는 자리)\n")
    W("    양식 : %s\n" % (", ".join(ref_disp) or "(조정에 처분손익 없음)"))
    W("    산출물 : %s\n" % (", ".join(ours_disp) or "(조정에 처분손익 없음)"))
    if disp_extra:
        bad += len(disp_extra)
        W("    !! 산출물에만 조정한 처분손익: %s\n" % ", ".join(disp_extra))
        W("       그 자산의 현금흐름이 영업활동이면 조정하지 않는다. 조정과 자산\n"
          "       증감이 서로 상쇄되어 **영업활동 합계는 맞으므로** 산술로는 안 잡힌다\n")
    else:
        W("    -> 같다\n")

    W("\n[3] 양식 전문  (아래는 사람이 읽는다. 줄 이름과 묶음을 눈으로 맞춘다)\n")
    for ln in form.get("lines", []):
        W("    %-46s %20s\n" % (ln["name"][:46], ln.get("당기", "")))

    W("\n" + "=" * 78 + "\n")
    if bad:
        W("갈리는 자리 %d건. 하나씩 판단한다\n" % bad)
        return 1
    W("직접법 줄과 처분손익 처리가 양식과 같다\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
