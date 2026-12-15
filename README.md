# 클로드로 바로 끝내는 현금흐름표 실무: 스킬키트와 실습자료

《클로드로 바로 끝내는 현금흐름표 실무》(김영남) 독자를 위한 저장소입니다. 책 끝의 「자료 받는 곳」이 안내하는 자료가 모두 여기에 있습니다.

| 폴더 | 담은 것 |
|---|---|
| `dist/cashflow-reader/` | 현금흐름표 작성 스킬키트 (독자판). 작업지시서, 계정 유형별 판단 기준, 입력 점검･산술 검증･엑셀 재계산 대사 도구 |
| `자료/` | 정산표 양식 2종, 실습자료(㈜한빛코어와 Shonan Red), 참고자료 F･H･연결 참고 문서, 작성 자료. 안내는 [`자료/README.md`](자료/README.md) |
| `examples/` | 실습자료 07･10･11을 다시 만드는 가상회사 입력 (정산표, 배분, 설정) |

㈜한빛코어와 Shonan Red Co., Ltd.는 책을 위해 만든 가상의 회사입니다. 실재하는 회사･거래와 관계가 없습니다.

## 내려받기

웹 화면에서 「Code - Download ZIP」을 누르거나 `git clone` 으로 복제합니다. 엑셀 양식과 실습자료는 파일만 받아도 되고, 스킬을 설치하지 않아도 책 2부부터의 검증은 그대로 따라 할 수 있습니다.

## 스킬 설치

Claude Code 에서 두 줄을 차례로 입력합니다.

```
/plugin marketplace add youngnamcpa/cashflow-skill
/plugin install cashflow@cashflow-skill
```

설치되면 「현표 작성해줘」라고 말하거나 `/cashflow:cashflow` 로 부릅니다. 새 판은 `/plugin marketplace update cashflow-skill` 로 받습니다.

수동으로 설치하려면 `dist/cashflow-reader/skills/cashflow` 폴더를 `<홈 폴더>/.claude/skills/cashflow/` 로 복사하고 `/cashflow` 로 부릅니다. 준비물(파이썬 패키지, DART 인증키)은 한 번만 점검합니다.

```
python dist/cashflow-reader/skills/cashflow/kit/설치.py
```

## 시험

키트를 고쳤으면 저장소 루트에서 네 줄을 돌립니다. 끝에 「불일치 0건」「기대와 다른 것 0건」이 나와야 합니다. 파이썬 수식 재계산 도구(pycel)가 깔려 있어야 산출 엑셀의 수식까지 확인합니다(`설치.py` 가 깝니다).

```
python tests/run_examples.py
python tests/mutations.py
python tests/wtb_cases.py
python tests/kit_units.py
```

파이썬은 3.10~3.13 을 씁니다(권장 3.12). 3.14 이상에서는 수식 재계산 도구(pycel)가 돌지 않아 `설치.py` 가 멈추고 새 환경 만드는 법을 안내합니다. 맥이라면 `brew install python@3.13` 뒤 `python3.13 -m venv .venv` 로 환경을 만들고 `.venv/bin/python` 으로 돌립니다.

맥·리눅스처럼 `python` 명령이 없는 환경에서는 위 명령의 `python` 을 `python3` 로 바꿔 칩니다. 패키지 설치가 막히면(홈브루 파이썬, PEP 668) `설치.py --전용환경` 이 만든 전용 환경의 파이썬으로 돌립니다. 결함별 회귀 시험은 `python tests/regressions.py` 로 따로 돌립니다(끝에 「불일치 0건」).

판마다 바뀐 것은 [`CHANGELOG.md`](CHANGELOG.md) 에 있습니다.

## 작성 기준

스킬은 실행할 때 작성 기준을 묻습니다.

| 기준 | 쓰는 때 | 공시용 시트 | 주석 초안 |
|---|---|---|---|
| K-IFRS 종전 기준 (제1001호, 개정 전 제1007호) | 2026년 결산까지 | `공시용(CF)` | `CF주석_종전` |
| K-IFRS 제1118호 (개정 제1007호) | 2027년 1월 1일 이후 시작 회계연도, 그 비교기간 재작성 | `공시용(CF)_1118` | `CF주석_1118` |
| 일반기업회계기준 | 비상장 일반기업 | `공시용(CF)` | `CF주석 검토` |

## DART 인증키

스킬에는 DART(전자공시시스템) 인증키가 들어 있지 않습니다. 전기 공시를 자동으로 받아 오려면 <https://opendart.fss.or.kr> 에서 인증키를 무료로 발급받아 본인 컴퓨터에 넣습니다. 인증키가 없어도 스킬은 보관한 전기 재무제표 파일에서 양식을 읽습니다.

## 유의할 점

실습자료와 참고자료는 독자 여러분의 학습과 실무 활용을 위해 공개한 자료입니다. 지은이의 허락 없이 상업적 목적으로 복제하거나 유료 강의･출판물 등에 재배포하지 말아 주십시오.

스킬이 만든 현금흐름표와 주석은 초안입니다. 결산에 넣기 전에 책 6장의 점검을 거치고, 활동 분류와 주석 공시 여부는 회계사가 판단합니다.

문의: 김영남 회계사 (daboong501@gmail.com)
