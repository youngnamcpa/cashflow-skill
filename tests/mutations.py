"""실패 유형 시험 — 맞는 배분에 오류를 하나씩 심어 키트가 잡는지 본다.

    python tests/mutations.py

각 항목은 (이름, 사례, 변형 함수, 기대) 이다. 기대는 둘 중 하나다.
  "막음:<문구>"  cf_run 이 0 이 아닌 코드로 끝나고 출력에 <문구> 가 있어야 한다
  "통과"         산술로는 안 잡히는 오류. 통과하는 것이 정상이며, 그 한계를 기록해 둔다
종료코드 0 = 기대와 전부 같다.
"""
import copy
import json
import os
import shutil
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KIT = os.path.join(ROOT, "dist", "cashflow-reader", "skills", "cashflow", "kit")
HB = os.path.join(ROOT, "examples", "한빛코어_별도")
SR = os.path.join(ROOT, "examples", "ShonanRed_환산")
T1 = os.path.join(ROOT, "tests", "cases", "T1_일반기업_계정명상이")


def find(al, **kw):
    for x in al:
        if all(x.get(k) == v for k, v in kw.items()):
            return x
    raise KeyError(kw)


def m_one_sided_nc(d):
    al = d["allocations"]
    x = find(al, group="NC_DR", tag="신규 리스 인식")
    al.remove(x)


def m_blank_basis(d):
    find(d["allocations"], account="받을어음")["basis"] = ""


def m_typo(d):
    find(d["allocations"], account="받을어음")["account"] = "받을 어음x"


def m_sign_flip(d):
    x = find(d["allocations"], account="기계장치", group="INV_OUT")
    x["amount"] = -x["amount"]


def m_drop_fx(d):
    d["allocations"] = [x for x in d["allocations"] if x.get("group") != "FX"]


def m_dep_to_invest(d):
    x = next(x for x in d["allocations"] if x.get("group") == "EXP" and x.get("tag") == "감가상각비")
    x["group"], x["tag"] = "INV_IN", "유형자산의 처분"


def m_payable_to_wc(d):
    x = find(d["allocations"], account="미지급금", group="INV_OUT")
    x["group"], x["tag"] = "WC", "영업활동 자산·부채의 증감"


def m_net_borrowing(d):
    al = d["allocations"]
    i = find(al, account="단기차입금", group="FIN_IN")
    o = find(al, account="단기차입금", group="FIN_OUT")
    i["amount"] += o["amount"]
    i["tag"] = "단기차입금의 순증감"
    al.remove(o)


def m_dir_against_policy(d):
    d["inputs"]["회계정책"]["이자의 지급"] = "재무"


def m_ni_twice(d):
    d["allocations"].insert(0, {"account": "이월이익잉여금", "group": "NI", "tag": None,
                                "amount": -759720000, "source": "IS", "basis": "당기순손실"})
    d["allocations"][0]["source"] = "손익계산서"


def m_drop_cip_pair(d):
    d["allocations"] = [x for x in d["allocations"] if x.get("tag") != "건설중인자산 본계정 대체"]


def m_dividend_twice(d):
    # 배당금수익 조정과 직접법 짝을 엔진의 자동 배정 대상(미수금)이 아닌 계정에 적는다.
    # 엔진이 미수금에 또 붙여 손익 조정이 두 번 잡힌다 (독자 실행 시뮬레이션 세 모델이 모두 밟은 곳)
    for x in d["allocations"]:
        if x.get("account") == "미수금" and x.get("tag") in ("배당금수익", "배당의 수취"):
            x["account"] = "미수수익"


def m_t1_payable_to_wc(d):
    x = find(d["allocations"], account="미지급금", group="INV_OUT")
    x["group"], x["tag"] = "WC", "영업활동 자산·부채의 증감"


CASES = [
    ("편면 비현금 (신규 리스 차변 누락)", HB, m_one_sided_nc, "막음:비현금"),
    ("근거 빈칸", HB, m_blank_basis, "막음:basis 가 비어 있다"),
    ("계정명 오타", HB, m_typo, "막음:정산표에 없는 계정"),
    ("부호 반전 (기계장치 취득)", HB, m_sign_flip, "막음:닫히지 않았다"),
    ("환율변동효과 누락 (Shonan Red)", SR, m_drop_fx, "막음:만큼 다르다"),
    ("감가상각비를 투자활동으로", HB, m_dep_to_invest, "막음:손익 대사"),
    ("설비 미지급금 지급을 운전자본으로", HB, m_payable_to_wc, "막음:분개장 직접법"),
    ("단기차입금 차입·상환 순액 (활동 합계는 같다. 확인 필요로만 짚는다)", HB, m_net_borrowing, "통과"),
    ("이자 지급 정책과 그룹 어긋남", HB, m_dir_against_policy, "막음:정책"),
    ("당기순이익 이중 입력", HB, m_ni_twice, "막음:두 번 들어갔다"),
    ("건설중인자산 대체 누락", HB, m_drop_cip_pair, "막음:닫히지 않았다"),
    ("T1 전기 설비 미지급금 지급을 운전자본으로 (일반기업, KICPA-2022-25 유형)", T1, m_t1_payable_to_wc, "막음:분개장 직접법"),
    ("배당금수익을 엔진 대상 계정이 아닌 곳에 (자동 배정과 겹침)", HB, m_dividend_twice, "막음:두 번 잡혔다"),
]


def run_case(name, base, fn, want):
    tmp = tempfile.mkdtemp(prefix="cf_mut_")
    try:
        for f in os.listdir(base):
            if f.endswith((".xlsx", ".json")):
                shutil.copy(os.path.join(base, f), tmp)
        case = json.load(open(os.path.join(base, "case.json"), encoding="utf-8"))
        ap = os.path.join(tmp, case["allocs"][0])
        d = json.load(open(ap, encoding="utf-8"))
        fn(d)
        json.dump(d, open(ap, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        cmd = [sys.executable, os.path.join(KIT, "cf_run.py"), "--map", os.path.join(tmp, case["map"]),
               "--alloc", ap, "--out", os.path.join(tmp, "out.xlsx"), "--gate", "strict"]
        if case.get("basis"):
            cmd += ["--basis", case["basis"]]
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
        p = subprocess.run(cmd, cwd=tmp, env=env, capture_output=True)
        out = p.stdout.decode("utf-8", "replace") + p.stderr.decode("utf-8", "replace")
        caught = p.returncode != 0
        if want == "통과":
            ok = not caught
        else:
            ok = caught and want.split(":", 1)[1] in out
        # 처음 걸린 줄 하나를 보여 준다
        hit = ""
        for line in out.splitlines():
            if want.startswith("막음") and want.split(":", 1)[1] in line:
                hit = line.strip()
                break
        if not hit and caught:
            for line in out.splitlines():
                if line.strip().startswith(("#", "!!", "거부", "맞지 않는")) or "다르다" in line:
                    hit = line.strip()
                    break
        return ok, caught, p.returncode, hit[:150]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def main():
    bad = 0
    print("%-40s %-6s %-5s %s" % ("유형", "기대", "결과", "키트가 낸 말 (처음 한 줄)"))
    for name, base, fn, want in CASES:
        ok, caught, rc, hit = run_case(name, base, fn, want)
        bad += 0 if ok else 1
        print("%-40s %-6s %-5s %s" % (name[:40], want.split(":")[0], ("막음" if caught else "통과") + ("" if ok else " !!"), hit))
    print("유형 %d건, 기대와 다른 것 %d건" % (len(CASES), bad))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
