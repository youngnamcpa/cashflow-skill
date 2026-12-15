# -*- coding: utf-8 -*-
"""배분 근거 대조 — 배분 한 줄 한 줄을 원자료에서 독립적으로 다시 찾는다.

왜 필요한가. 검증기는 배분 **사이의** 산술을 본다. 배분에 적힌 숫자 자체가
원자료와 다르면(전표 오독, 옮겨 적다 틀림, 총액을 순액으로 요약) 산술은 그대로
닫힌다. 예: 잔액 증감만 보고 원장 총액을 안 봐서 순액 처리를 놓치거나,
미수수익 전체를 이자로 오인해 금액이 어긋난다. 둘 다 원자료를 열면 바로 보인다.

원칙 세 가지.

    · 확인자는 **검색만** 한다. 현금흐름표가 무엇인지 알 필요도 없다.
      배분의 논리를 알려주지 않는다 — 알려주면 그 논리에 끌려간다.
    · 대사는 **코드가** 한다. 확인자는 찾은 위치·금액·인용을 돌려줄 뿐이고,
      맞다/틀리다 판정은 이 스크립트가 숫자로 한다.
    · 기준 적용 판단(활동 분류, 조정 제외)은 확인 대상이 아니다.
      그것은 회계사 몫이므로 따로 목록으로 뽑아 준다.

배분은 세 갈래로 나뉜다.

    앵커됨   source 가 정산표(BS/IS/WTB)다. 엔진이 정산표에서 직접 읽었으므로
            이미 원천과 붙어 있다. 다시 확인할 것이 없다.
    확인대상  source 가 원장·명세서다. 사람이 옮겨 적은 숫자다. --doc 로 준
            자료에서 독립 확인자가 다시 찾는다.
    판단     어느 자료와도 안 붙는다 (재분류, 기준 적용). 회계사 목록으로 간다.

사용법 — 두 단계.

    [1] 요청 생성 (배분 -> 확인 요청 묶음)

        python cf_evidence.py make --alloc cf_alloc.json \
            --doc "보조부원장=C:\\...\\원장.xlsb" \
            --doc "결산명세서=C:\\...\\명세서.xlsx" \
            --out-dir 근거확인

        근거확인/ 에 요청서(요청_자료명_N.md)와 요청목록.json 이 생긴다.
        요청서 하나를 독립 확인자(에이전트든 사람이든)에게 통째로 준다.
        확인자는 요청서 안의 JSON 형식으로만 답한다.

    [2] 응답 대사 (확인 결과 -> 판정)

        python cf_evidence.py check --requests 근거확인/요청목록.json \
            --response 근거확인/응답_원장.json --response ...

        판정: 일치 / 불일치 / 못찾음 / 무응답. 불일치가 있으면 종료코드 1.

금액 비교는 절대값으로 한다. 배분의 부호는 CF 표시 규약이고 원자료의 부호는
차대 방향이라 서로 다른 언어다. 옮겨 적기 오류(이 도구의 표적)는 절대값으로
잡히고, 방향은 인용문을 사람이 본다.

종료코드  0 전부 일치(또는 요청 생성 완료) / 1 불일치·못찾음 있음 / 2 입력 오류
"""
from __future__ import unicode_literals

import argparse
import io
import json
import os
import re
import sys

EPS = 0.5

# source 가 정산표를 가리키는 신호. 엔진이 직접 읽은 것이라 재확인이 무의미하다.
ANCHOR = re.compile(r"정산표|WTB|W?BS\b|W?PL\b|\bIS\b|BS\s*\d|IS\s*\d|손익계산서|재무상태표")


def _u():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def norm(s):
    return re.sub(r"\s+", "", str(s or ""))


def fmt(v):
    return "{:,.0f}".format(float(v))


def classify(alloc, doc_keys):
    """배분 한 건이 어느 갈래인지. --doc 키와 붙으면 확인대상.

    배분에 "확인": "판단" 을 적으면 검색 대상에서 뺀다. 원자료에 그대로 있는
    숫자가 아니라 **산식으로 파생시킨 금액**(예: 제거 총액에서 처분손익을 뺀
    잔여)이 그렇다. 파생 금액을 검색시키면 확인자가 정직하게 '못찾음' 을
    돌려주는데, 그것은 오류가 아니라 분류가 틀린 것이다.
    """
    ov = norm(alloc.get("확인") or alloc.get("evidence") or "")
    if ov in ("판단", "파생", "제외"):
        return "판단", None
    src = norm(alloc.get("source") or "")
    for k in doc_keys:
        nk = norm(k)
        if nk and (nk in src or src.startswith(nk[:4])):
            return "확인대상", k
    if ANCHOR.search(alloc.get("source") or ""):
        return "앵커됨", None
    return "판단", None


PROMPT_HEAD = """\
# 자료 확인 요청

너는 회계 자료 검색 담당이다. 아래 파일을 열어 항목마다 지시된 금액을 찾아라.

**규칙 — 반드시 지킨다**
1. 검색만 한다. 이 금액이 왜 필요한지 추측하거나 판단하지 않는다.
2. 찾은 그대로 인용한다. 지시된 금액과 달라도 **찾은 값을 그대로** 적는다.
   맞춰 주려고 하지 마라 — 다른 값이 나오는 것이 이 작업의 목적이다.
3. 못 찾으면 못 찾았다고 적는다. 비슷한 것을 대신 넣지 않는다.
4. 금액은 원자료에 적힌 양수 그대로 적고, 방향(차변/대변/입금/출금)은 note 에 적는다.
5. 파이썬(openpyxl, pyxlsb 설치됨)으로 파일을 읽어라. 수치는 반드시 파일에서
   읽은 값이어야 한다. 기억이나 계산으로 만들지 마라.

**파일**: {path}

**항목** — 각 항목의 계정·맥락 근처에서 금액을 찾는다. 금액이 여러 건의 합이면
구성 내역을 quote 에 적는다.

{items}

**응답 형식** — 마지막 응답은 아래 JSON 배열 **만** 출력한다. 설명문 금지.

```
[
 {{"id": "...", "found": true, "location": "시트/행/전표번호",
   "amount": 12345, "quote": "원자료 문구·구성 그대로", "note": "차변/대변 등"}},
 {{"id": "...", "found": false, "location": "", "amount": null,
   "quote": "", "note": "찾아본 방법"}}
]
```
"""


def cmd_make(a):
    allocs = []
    for p in a.alloc:
        d = json.load(io.open(p, encoding="utf-8"))
        allocs += (d.get("allocations") or [])
    docs = {}
    for spec in (a.doc or []):
        if "=" not in spec:
            sys.stdout.write("--doc 형식은 키=경로 다: %s\n" % spec)
            return 2
        k, v = spec.split("=", 1)
        if not os.path.exists(v):
            sys.stdout.write("자료 파일이 없다: %s\n" % v)
            return 2
        docs[k.strip()] = v.strip()

    os.makedirs(a.out_dir, exist_ok=True)
    groups, anchored, judgment = {}, [], []
    for i, x in enumerate(allocs):
        kind, doc = classify(x, docs.keys())
        item = {"id": "E%03d" % (i + 1), "account": x.get("account"),
                "tag": x.get("tag"), "amount": float(x.get("amount") or 0),
                "source": x.get("source"), "basis": x.get("basis")}
        if kind == "확인대상":
            groups.setdefault(doc, []).append(item)
        elif kind == "앵커됨":
            anchored.append(item)
        else:
            judgment.append(item)

    manifest = {"docs": docs, "items": [], "생성원칙":
                "확인자는 검색만 한다. 대사는 check 가 절대값으로 한다"}
    n_req = 0
    for doc, items in groups.items():
        for ci in range(0, len(items), a.chunk):
            chunk = items[ci:ci + a.chunk]
            n_req += 1
            lines = []
            for it in chunk:
                lines.append(
                    "- id **%s** | 계정 `%s` | 금액 **%s** | 맥락: %s"
                    % (it["id"], it["account"], fmt(abs(it["amount"])),
                       ("%s / %s" % (it["source"], (it["basis"] or "")[:90]))))
                manifest["items"].append(dict(it, doc=doc))
            body = PROMPT_HEAD.format(path=docs[doc], items="\n".join(lines))
            fn = os.path.join(a.out_dir, "요청_%s_%d.md" % (norm(doc)[:12], n_req))
            io.open(fn, "w", encoding="utf-8").write(body)
            sys.stdout.write("요청서: %s  (%d항목)\n" % (fn, len(chunk)))

    jf = os.path.join(a.out_dir, "판단목록.md")
    with io.open(jf, "w", encoding="utf-8") as f:
        f.write("# 판단 항목 — 자료 검색으로 확인되지 않는다. 회계사가 본다\n\n")
        for it in judgment:
            f.write("- %s / %s / %s\n  근거: %s\n"
                    % (it["account"], it["tag"], fmt(it["amount"]),
                       it["basis"] or "(없음)"))
    mf = os.path.join(a.out_dir, "요청목록.json")
    json.dump(manifest, io.open(mf, "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    sys.stdout.write(
        "\n배분 %d건 -> 확인대상 %d / 앵커됨(정산표) %d / 판단 %d\n"
        "요청목록: %s\n판단목록: %s\n"
        "요청서를 독립 확인자에게 주고, 응답 JSON 을 받아 check 로 대사한다\n"
        % (len(allocs), len(manifest["items"]), len(anchored), len(judgment),
           mf, jf))
    return 0


def cmd_check(a):
    man = json.load(io.open(a.requests, encoding="utf-8"))
    resp = {}
    for p in a.response:
        raw = io.open(p, encoding="utf-8").read()
        m = re.search(r"\[.*\]", raw, re.S)   # 앞뒤 설명이 섞여 와도 배열만 집는다
        if not m:
            sys.stdout.write("응답에서 JSON 배열을 못 찾았다: %s\n" % p)
            return 2
        for r in json.loads(m.group(0)):
            resp[str(r.get("id"))] = r

    ok = miss = bad = silent = 0
    rows = []
    for it in man["items"]:
        r = resp.get(it["id"])
        want = abs(float(it["amount"]))
        if r is None:
            rows.append((it, "무응답", None, "")); silent += 1
        elif not r.get("found"):
            rows.append((it, "못찾음", None, r.get("note") or "")); miss += 1
        else:
            got = abs(float(r.get("amount") or 0))
            if abs(got - want) <= EPS:
                rows.append((it, "일치", got, r.get("location") or "")); ok += 1
            else:
                rows.append((it, "불일치", got,
                             "%s | %s" % (r.get("location") or "",
                                          (r.get("quote") or "")[:60])))
                bad += 1

    sys.stdout.write("근거 대조  %d항목: 일치 %d / 불일치 %d / 못찾음 %d / 무응답 %d\n"
                     % (len(man["items"]), ok, bad, miss, silent))
    sys.stdout.write("%-5s %-22s %-24s %14s %14s  %s\n"
                     % ("id", "계정", "표시항목", "배분|금액|", "확인 금액", "판정·위치"))
    for it, verdict, got, note in rows:
        if verdict == "일치" and not a.all:
            continue
        sys.stdout.write("%-5s %-22s %-24s %14s %14s  %s %s\n"
                         % (it["id"], str(it["account"])[:22], str(it["tag"])[:24],
                            fmt(abs(it["amount"])),
                            fmt(got) if got is not None else "-",
                            verdict, note[:70]))
    if bad or miss or silent:
        sys.stdout.write("불일치는 원자료가 맞고 배분이 틀렸을 가능성부터 본다.\n"
                         "못찾음·무응답은 통과가 아니다 — 요청서를 나눠 다시 확인한다\n")
    return 0 if (bad + miss + silent) == 0 else 1


def main():
    _u()
    ap = argparse.ArgumentParser(description="배분 근거 대조")
    sub = ap.add_subparsers(dest="cmd", required=True)
    mk = sub.add_parser("make", help="배분 -> 확인 요청 생성")
    mk.add_argument("--alloc", action="append", required=True)
    mk.add_argument("--doc", action="append", default=[],
                    help="자료. 키=경로. 키는 배분의 source 문구와 겹쳐야 붙는다")
    mk.add_argument("--out-dir", default="근거확인")
    mk.add_argument("--chunk", type=int, default=12,
                    help="요청서 하나당 항목 수 (기본 12)")
    ck = sub.add_parser("check", help="응답 -> 대사")
    ck.add_argument("--requests", required=True, help="요청목록.json")
    ck.add_argument("--response", action="append", required=True)
    ck.add_argument("--all", action="store_true", help="일치 항목도 출력")
    a = ap.parse_args()
    return cmd_make(a) if a.cmd == "make" else cmd_check(a)


if __name__ == "__main__":
    sys.exit(main())
