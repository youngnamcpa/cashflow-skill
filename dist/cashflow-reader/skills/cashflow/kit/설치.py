# -*- coding: utf-8 -*-
"""현금흐름표 스킬을 쓰기 전에 한 번 돌린다. 필요한 것을 갖춰 준다.

    python 설치.py               확인하고, 없는 패키지를 깐다
    python 설치.py --확인만      깔지 않고 상태만 본다 (--check)
    python 설치.py --전용환경    시스템 파이썬에 깔 수 없을 때(맥 홈브루 등) 홈 폴더에
                                 스킬 전용 환경 ~/.cashflow-venv 를 만들고 거기에 깐다 (--venv)
    python 설치.py --키입력      DART 인증키를 화면에 보이지 않게 넣는다

    맥·리눅스에는 python 명령이 없고 python3 만 있는 경우가 많다. 그때는 python3 으로 부른다.
    마지막 줄에 「kit 명령에 쓸 파이썬」 경로가 찍힌다. 그 뒤의 명령은 전부 그 파이썬으로 돌린다.

무엇을 하는가

    [1] 파이썬 버전 확인            3.10~3.13 (권장 3.12). 3.14 이상이면 멈추고 새 환경을 안내한다
    [2] 필요한 패키지 설치          openpyxl / pycel / pyxlsb
    [3] DART 인증키 확인·저장       없으면 발급 방법을 안내하고 받아 둔다
    [4] 동작 확인                   실제로 불러와 본다

종료코드
    0 준비됨 / 1 고칠 것 있음 / 3 시스템 파이썬이 설치를 막는다 (--전용환경 으로 다시 돌린다)

인증키에 대하여

    **이 스킬에는 인증키가 들어 있지 않다.** 이용자가 본인 키를 직접 발급해
    본인 PC 에 저장한다. 무료이고 1 분이면 된다.

        https://opendart.fss.or.kr  ->  인증키 신청/관리  ->  발급

    이 스크립트로 넣으면 입력하는 동안 화면에 찍히지 않고 홈 폴더의
    `.dart_key` 파일에 저장된다. 키를 채팅창에 붙여넣거나 명령줄 인수로
    넘기지 않는다 — 그러면 대화 기록과 셸 기록에 남는다.

    인증키는 전기 공시 현금흐름표를 자동으로 받아올 때만 쓴다. 없어도 나머지
    기능은 전부 돈다.
"""
from __future__ import unicode_literals

import io
import os
import subprocess
import sys

# (import 이름, pip 이름, 없으면 무엇이 안 되는가, 필수인가)
PACKAGES = [
    ("openpyxl", "openpyxl", "엑셀을 읽고 쓴다. 이것이 없으면 아무것도 안 된다", True),
    ("pycel", "pycel", "산출 엑셀을 다시 계산해 검증한다. 없으면 이 검증을 건너뛴다", False),
    ("pyxlsb", "pyxlsb", ".xlsb 형식 원장을 읽는다. 그런 원장이 없으면 필요 없다", False),
]

KEY_URL = "https://opendart.fss.or.kr"
KEY_PATH = os.path.join(os.path.expanduser("~"), ".dart_key")
VENV_DIR = os.path.join(os.path.expanduser("~"), ".cashflow-venv")
WIN = os.name == "nt"
MAC = sys.platform == "darwin"

ARGS = set(sys.argv[1:])
CHECK_ONLY = bool(ARGS & {"--확인만", "--check"})
WANT_VENV = bool(ARGS & {"--전용환경", "--venv"})
ASK_KEY = bool(ARGS & {"--키입력", "--key"})


def W(s):
    sys.stdout.write(s)
    sys.stdout.flush()


def _utf8():
    enc = (getattr(sys.stdout, "encoding", "") or "").lower().replace("-", "")
    if enc != "utf8":
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def _q(p):
    return '"%s"' % p if (" " in p or not p.isascii()) else p


def _me():
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "설치.py")


def _venv_python():
    return os.path.join(VENV_DIR, "Scripts", "python.exe") if WIN \
        else os.path.join(VENV_DIR, "bin", "python")


def step_python():
    W("[1] 파이썬 버전\n")
    v = sys.version_info
    W("    %d.%d.%d  (%s)\n" % (v.major, v.minor, v.micro, sys.executable))
    if (v.major, v.minor) < (3, 8):
        W("    !! 3.8 이상이 필요하다. 3.10~3.13 파이썬을 설치한 뒤 다시 돌린다\n")
        return False
    if (v.major, v.minor) >= (3, 14):
        # pycel(수식 재계산 도구)이 3.14 에서 없어진 ast.Str 를 써서 재계산 대사가 깨진다
        W("    !! 3.14 이상은 아직 쓸 수 없다. 수식 재계산 도구(pycel)가 이 판에서 돌지 않는다\n")
        W("       3.10~3.13 으로 새 환경을 만드세요. 맥 예:\n")
        W("         brew install python@3.13\n")
        W("         python3.13 -m venv .venv\n")
        W("         .venv/bin/python 설치.py\n")
        W("       윈도 예: winget install -e --id Python.Python.3.12  (새 터미널에서 py -3.12 설치.py)\n")
        return False
    W("    OK\n\n")
    return True


def _missing():
    out = []
    for mod, pkg, why, need in PACKAGES:
        try:
            __import__(mod)
            W("    있음   %-10s %s\n" % (pkg, why))
        except ImportError:
            W("    없음   %-10s %s\n" % (pkg, why))
            out.append((mod, pkg, why, need))
    return out


def step_packages():
    """돌려주는 값: True 준비됨 / False 필수 패키지 실패 / 'pep668' 시스템이 막음"""
    W("[2] 필요한 패키지\n")
    missing = _missing()
    if not missing:
        W("    전부 갖춰져 있다\n\n")
        return True
    if CHECK_ONLY:
        if any(m[3] for m in missing):
            W("\n    !! 필수 패키지가 없다: %s\n" % ", ".join(m[1] for m in missing if m[3]))
        W("\n    --확인만 이라 깔지 않았다. 깔려면 옵션 없이 다시 돌린다\n\n")
        return not any(m[3] for m in missing)

    W("\n    %d개를 설치한다. 인터넷이 필요하다\n" % len(missing))
    ok = True
    blocked = False
    for mod, pkg, why, need in missing:
        W("    설치 중: %s ... " % pkg)
        try:
            r = subprocess.run([sys.executable, "-m", "pip", "install", "-q", pkg],
                               capture_output=True, text=True, timeout=600)
        except Exception as e:
            W("실패 (%s)\n" % str(e)[:60])
            ok = ok and not need
            continue
        if r.returncode == 0:
            W("됐다\n")
            continue
        err = (r.stderr or "") + (r.stdout or "")
        if "externally-managed-environment" in err or "externally managed" in err:
            W("막혔다 (이 파이썬은 운영체제가 관리한다, PEP 668)\n")
            blocked = True
            break
        tail = err.strip().splitlines()
        W("실패\n      %s\n" % (tail[-1][:100] if tail else "원인 불명"))
        W("      직접: %s -m pip install %s\n" % (_q(sys.executable), pkg))
        if need:
            ok = False
    W("\n")
    if blocked:
        W("    이 파이썬(%s)에는 패키지를 직접 깔 수 없다.\n" % sys.executable)
        W("    맥의 홈브루 파이썬에서 흔하다. 시스템 파이썬은 건드리지 않고, 홈 폴더에\n")
        W("    스킬 전용 환경을 만들어 거기에 깐다. 아래 한 줄을 돌린다\n\n")
        W("        %s %s --전용환경\n\n" % (_q(sys.executable), _q(_me())))
        W("    만들어지는 곳: %s (지우면 원래대로다)\n\n" % VENV_DIR)
        return "pep668"
    return ok


def step_venv():
    """--전용환경: 홈 폴더에 venv 를 만들고 패키지를 깐 뒤 그 파이썬으로 다시 확인한다"""
    vpy = _venv_python()
    W("[전용환경] %s\n" % VENV_DIR)
    if not os.path.exists(vpy):
        W("    만드는 중 ... ")
        r = subprocess.run([sys.executable, "-m", "venv", VENV_DIR],
                           capture_output=True, text=True)
        if r.returncode != 0 or not os.path.exists(vpy):
            W("실패\n      %s\n" % ((r.stderr or r.stdout or "원인 불명").strip()[-200:]))
            if not WIN and not MAC:
                W("      리눅스면 python3-venv 패키지가 필요할 수 있다\n")
            return 1
        W("됐다\n")
    else:
        W("    이미 있다\n")
    W("    패키지 설치 중 (openpyxl pycel pyxlsb) ... ")
    r = subprocess.run([vpy, "-m", "pip", "install", "-q", "openpyxl", "pycel", "pyxlsb"],
                       capture_output=True, text=True, timeout=900)
    if r.returncode != 0:
        tail = (r.stderr or r.stdout or "").strip().splitlines()
        W("실패\n      %s\n" % (tail[-1][:120] if tail else "원인 불명"))
        return 1
    W("됐다\n\n    전용 파이썬으로 다시 확인한다\n\n")
    argv = [vpy, _me(), "--확인만"] + (["--키입력"] if ASK_KEY else [])
    return subprocess.call(argv)


def _read_key():
    try:
        for line in io.open(KEY_PATH, encoding="utf-8-sig"):
            v = line.strip()
            if v and not v.startswith("#"):
                return v
    except OSError:
        pass
    return None


def _key_file_howto():
    if WIN:
        W("    (2) 메모장으로 아래 파일을 만들고 인증키만 한 줄 적는다\n")
        W("        %s\n" % KEY_PATH)
        W("        · 파일 이름 앞의 점(.)을 빠뜨리지 않는다\n")
        W("        · 확장자는 없다 (.txt 가 붙지 않게 저장할 때 '모든 파일' 선택)\n\n")
    else:
        W("    (2) 터미널에서 편집기로 아래 파일을 만들고 인증키만 한 줄 적는다\n")
        W("        nano %s      (붙여넣고 Ctrl+O, Enter, Ctrl+X)\n" % KEY_PATH)
        if MAC:
            W("        · 텍스트 편집기(TextEdit)로 만들 때는 '포맷 > 일반 텍스트로 만들기' 후 저장하고\n")
            W("          .txt 가 붙지 않게 한다. 이름 앞의 점(.) 때문에 Finder 에서는 안 보인다\n")
        W("\n")


def step_key():
    W("[3] DART 인증키 (전기 공시를 자동으로 받아올 때만 쓴다)\n")
    k = _read_key()
    if k:
        # 값은 절대 찍지 않는다. 길이와 형태만 알린다.
        shape = "40자 16진수" if (len(k) == 40 and all(
            c in "0123456789abcdefABCDEF" for c in k)) else "형식이 특이하다"
        W("    이미 있다: %s  (%s)\n" % (KEY_PATH, shape))
        if shape != "40자 16진수":
            W("    !! DART 키는 보통 40자 16진수다. 잘못 붙여넣지 않았는지 본다\n")
        W("    OK\n\n")
        return True

    W("    아직 없다.\n")
    W("    발급: %s  ->  인증키 신청/관리  (무료, 1분)\n\n" % KEY_URL)

    # **기본은 물어보지 않는다.** getpass 는 입력이 없으면 그냥 멈춘다. AI 도구가
    # 대신 돌리면 아무 메시지 없이 몇 분씩 매달린다.
    # isatty() 는 환경에 따라 리다이렉트에도 True 를 돌려줘 믿을 수 없다. 그래서 **명시적으로 --키입력 을 준 때만** 물어본다.
    # 사람이 자기 터미널에서 그 옵션을 주는 경우뿐이므로 멈출 일이 없다.
    if not ASK_KEY:
        W("    넣는 방법은 두 가지다.\n\n")
        W("    (1) 터미널에서 아래를 돌린다. 붙여넣어도 화면에 안 보인다\n")
        W("        %s %s --키입력\n\n" % (_q(sys.executable), _q(_me())))
        _key_file_howto()
        W("    키를 대화창에 붙여넣지 않는다 — 대화 기록에 남는다\n")
        W("    키가 없어도 전기 공시 자동수신 말고는 전부 된다\n\n")
        return True

    W("    지금 넣으려면 붙여넣고 Enter. 건너뛰려면 그냥 Enter\n")
    W("    (입력하는 동안 화면에 보이지 않는다)\n")
    try:
        import getpass
        v = getpass.getpass("    인증키: ").strip()
    except Exception:
        W("    입력을 받지 못했다. 아래처럼 파일로 넣는다\n")
        _key_file_howto()
        return True

    if not v:
        W("    건너뛴다. 나중에 넣으려면 이 스크립트를 다시 돌린다\n")
        W("    (키가 없어도 전기 공시 자동수신 말고는 전부 된다)\n\n")
        return True
    if len(v) != 40 or not all(c in "0123456789abcdefABCDEF" for c in v):
        W("    !! 40자 16진수가 아니다. 저장하지 않았다. 다시 확인한다\n\n")
        return True
    with io.open(KEY_PATH, "w", encoding="utf-8") as f:
        f.write(v + "\n")
    try:
        os.chmod(KEY_PATH, 0o600)         # 윈도우에서는 큰 의미 없다
    except Exception:
        pass
    W("    저장했다: %s\n    OK\n\n" % KEY_PATH)
    return True


def step_smoke():
    W("[4] 동작 확인\n")
    here = os.path.dirname(os.path.abspath(__file__))
    ok = True
    try:
        import openpyxl                                   # noqa: F401
        W("    openpyxl 불러오기 OK\n")
    except ImportError as e:
        W("    openpyxl 불러오기 실패: %s\n" % e)
        ok = False
    for f in ("cf_run.py", "cf_verify.py", "현금흐름표_작업지시서.md",
              "engine/build_cf.py", "references/account_map.json"):
        p = os.path.join(here, f.replace("/", os.sep))
        W("    %-34s %s\n" % (f, "있음" if os.path.exists(p) else "없다 !!"))
        ok = ok and os.path.exists(p)
    W("\n")
    return ok


def main():
    _utf8()
    W("\n현금흐름표 작성 스킬 — 설치 확인\n")
    W("=" * 52 + "\n\n")
    if not step_python():
        W("판정: 파이썬부터 갖춘 뒤 다시 돌린다\n")
        return 1
    if WANT_VENV:
        return step_venv()
    pk = step_packages()
    if pk == "pep668":
        W("판정: 위의 --전용환경 한 줄을 돌린다 (이용자에게 알리고 동의를 받은 뒤)\n")
        return 3
    results = [pk, step_key(), step_smoke()]
    if all(results):
        W("판정: 준비됐다. 이제 Claude 에게 '현표 작성해줘' 라고 하면 된다\n")
        W("kit 명령에 쓸 파이썬: %s\n" % sys.executable)
        return 0
    W("판정: 위의 !! 표시를 해결한 뒤 다시 돌린다\n")
    return 1


if __name__ == "__main__":
    sys.exit(main())
