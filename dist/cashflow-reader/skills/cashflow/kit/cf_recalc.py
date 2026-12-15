# -*- coding: utf-8 -*-
"""산출 엑셀의 판정 칸을 다시 계산한다 — 연결정산표처럼 cf_recheck 가 다루지 않는 산출물용.

    python cf_recalc.py --xlsx 산출.xlsx
    python cf_recalc.py --xlsx 산출.xlsx --cache-from 회사원본.xlsx

시트를 훑어 `=IF(...,"OK",...)` 꼴의 판정 칸을 전부 찾고, 다시 계산해 「OK」가 아닌 칸을 알린다.
설정이 필요 없다. 계산 엔진은 이 순서로 고른다.

    1) pycel        파이썬 수식 계산기 (설치.py 가 깐다). 의존 칸만 계산하므로 빠르다
    2) LibreOffice  soffice 가 있으면 사본을 다시 계산해 값을 읽는다
    3) 둘 다 없으면  판정 칸 목록만 찍고, 엑셀에서 열어 확인하라고 알린다 (통과로 치지 않는다)

--cache-from: 회사 원본 정산표. 다른 워크북을 가리키는 칸은 그 파일이 옆에 없으면 다시 계산되지
않는다. pycel 로 계산할 때 그런 칸의 값을 원본에 저장돼 있던 값으로 채운다.

종료코드  0 판정 칸 전부 OK / 1 OK 아닌 칸이 있다 / 2 입력 오류 / 3 계산할 도구가 없다
"""
from __future__ import unicode_literals

import argparse
import glob
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)            # cf_pycel_plugins 를 pycel 이 찾게 한다

JUDGE = re.compile(r'"OK"', re.I)
EXT = re.compile(r"\[\d+\]")


def W(s):
    sys.stdout.write(s + "\n")


def _u():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def judge_cells(path):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    out, ext = [], []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    if JUDGE.search(v):
                        # 그 행 왼쪽의 글자 칸 가운데 가장 긴 것을 항목명으로 본다 (구분 칸보다 설명 칸)
                        texts = [ws.cell(row=c.row, column=cc).value for cc in range(1, c.column)]
                        texts = [t for t in texts if isinstance(t, str) and not t.startswith("=")]
                        label = max(texts, key=len) if texts else None
                        out.append((ws.title, c.coordinate, label or ""))
                    if EXT.search(v):
                        ext.append((ws.title, c.coordinate))
    if not out:
        for ws in wb.worksheets:
            hdr4 = {cc: str(ws.cell(row=4, column=cc).value or "").strip() for cc in range(1, min(15, ws.max_column + 1))}
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if not (isinstance(v, str) and v.startswith("=")):
                        continue
                    texts = [ws.cell(row=c.row, column=cc).value for cc in range(1, c.column)]
                    texts = [t.strip() for t in texts if isinstance(t, str) and not t.startswith("=")]
                    lbl = max(texts, key=len) if texts else ""
                    if "0 이어야 함" in lbl:
                        out.append((ws.title, c.coordinate, "[차이=0] " + lbl))
                    elif hdr4.get(c.column) == "검증" and "=" in v[1:]:
                        out.append((ws.title, c.coordinate, "[대사일치] " + lbl))
    return out, ext


def find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in ("/Applications/LibreOffice.app/Contents/MacOS/soffice",
              r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


def by_pycel(path, cells, ext, cache_from):
    from pycel import ExcelCompiler
    try:
        xl = ExcelCompiler(filename=path, plugins=("cf_pycel_plugins",))
    except TypeError:
        xl = ExcelCompiler(filename=path)
    if ext and cache_from:
        from openpyxl import load_workbook
        cv = load_workbook(cache_from, data_only=True)
        for sh, addr in ext:
            if sh in cv.sheetnames:
                try:
                    xl.set_value("'%s'!%s" % (sh, addr), cv[sh][addr].value)
                except Exception:
                    pass
    res = []
    for sh, addr, label in cells:
        try:
            v = xl.evaluate("'%s'!%s" % (sh, addr))
        except Exception as e:
            v = "평가불가 %s" % str(e)[:40]
        res.append((sh, addr, label, v))
    return res


def by_soffice(soffice, path, cells):
    from openpyxl import load_workbook
    tmp = tempfile.mkdtemp(prefix="cf_recalc_")
    try:
        src = os.path.join(tmp, "in.xlsx")
        shutil.copy(path, src)
        out = os.path.join(tmp, "out")
        os.makedirs(out)
        # 사용자 LibreOffice 설정과 섞이지 않게 임시 프로필을 쓴다
        prof = pathlib.Path(os.path.join(tmp, "profile")).resolve().as_uri()   # 윈도우는 file:///C:/...
        cmd = [soffice, "-env:UserInstallation=%s" % prof, "--headless", "--calc",
               "--convert-to", "xlsx", "--outdir", out, src]
        subprocess.run(cmd, capture_output=True, timeout=300)
        got = glob.glob(os.path.join(out, "*.xlsx"))
        if not got:
            return None
        wb = load_workbook(got[0], data_only=True)
        return [(sh, addr, label, wb[sh][addr].value) for sh, addr, label in cells]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def main():
    _u()
    ap = argparse.ArgumentParser(description="산출 엑셀의 판정 칸(OK/차이)을 다시 계산한다")
    ap.add_argument("--xlsx", required=True)
    ap.add_argument("--cache-from", help="외부 링크 칸의 값을 가져올 회사 원본")
    ap.add_argument("--engine", choices=("auto", "pycel", "soffice"), default="auto")
    a = ap.parse_args()
    if not os.path.exists(a.xlsx):
        W("파일이 없다: %s" % a.xlsx)
        return 2
    cells, ext = judge_cells(a.xlsx)
    W("판정 칸 %d개 (%s)" % (len(cells), os.path.basename(a.xlsx)))
    if not cells:
        W("판정 칸(=IF(...,\"OK\",...))을 못 찾았다. 검증 블록이 있는 산출물인지 본다")
        return 2
    if ext:
        W("!! 다른 워크북을 가리키는 칸 %d개: %s%s" % (
            len(ext), ", ".join("%s!%s" % x for x in ext[:6]), " ..." if len(ext) > 6 else ""))
        if not a.cache_from:
            W("   그 칸은 원본 워크북이 옆에 없으면 다시 계산되지 않는다. --cache-from 회사원본.xlsx 를 준다")
    res, how = None, None
    if a.engine in ("auto", "pycel"):
        try:
            import pycel  # noqa: F401
            res, how = by_pycel(a.xlsx, cells, ext, a.cache_from), "pycel"
        except ImportError:
            if a.engine == "pycel":
                W("pycel 이 없다.  python 설치.py 로 깐다")
                return 3
    if res is None and a.engine in ("auto", "soffice"):
        so = find_soffice()
        if so:
            res, how = by_soffice(so, a.xlsx, cells), "LibreOffice"
    if res is None:
        W("!! 다시 계산할 도구(pycel·LibreOffice)가 없다. 엑셀에서 파일을 열어 아래 칸이 전부 OK 인지 본다.")
        W("   통과로 치지 않는다")
        for sh, addr, label in cells:
            W("   %s!%s  %s" % (sh, addr, label))
        return 3
    def _is_ok(item):
        _lbl, _v = item[2] or "", item[3]
        if _lbl.startswith("[차이=0] "):
            return isinstance(_v, (int, float)) and not isinstance(_v, bool) and abs(float(_v)) < 1.0
        if _lbl.startswith("[대사일치] "):
            return _v is True or str(_v).strip().upper() in ("TRUE", "OK")
        return str(_v).strip() == "OK"

    bad = [x for x in res if not _is_ok(x)]
    W("계산: %s" % how)
    for x in res:
        sh, addr, label, v = x
        ok = _is_ok(x)
        W("  %-4s %s!%s  %s" % ("OK" if ok else "!!", sh, addr, (label or "")[:60]
                                + ("" if ok else "  -> %s" % v)))
    if bad:
        W("판정: OK 아닌 칸 %d개. 그 칸의 수식과 참조를 본다" % len(bad))
        return 1
    W("판정: 판정 칸 %d개 전부 OK" % len(res))
    return 0


if __name__ == "__main__":
    sys.exit(main())
