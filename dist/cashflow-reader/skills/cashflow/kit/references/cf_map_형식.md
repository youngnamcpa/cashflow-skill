# cf_map.json 형식

정산표(WTB) 파일이 어디 있고 어느 시트·행·열을 읽는지 적는 설정이다. 회사마다 한 번 만든다.
정산표가 없고 재무제표만 있으면 `cf_wtb.py` 가 정산표와 이 파일의 골격을 만든다.
경로는 이 파일이 있는 폴더 기준의 상대경로로 써도 된다.

```json
{
 "source_file": "정산표.xlsx",
 "meta": {
  "entity": "주식회사 ○○",
  "cur_end": "2026-06-30",
  "pri_end": "2025-12-31",
  "cur_period_label": "제21기 반기 2026.01.01 ~ 2026.06.30",
  "pri_period_label": "제20기 반기 2025.01.01 ~ 2025.06.30",
  "gaap": "kifrs1118"
 },
 "wtb_bs": {
  "sheet": "WBS", "first_row": 3, "last_row": 67,
  "col_account": 1, "col_cur": 3, "col_pri": 2,
  "cash_subtotal_row": 2,
  "section_rows": {"asset": 3, "liability": 45, "equity": 60}
 },
 "wtb_pl": {
  "sheet": "WPL", "first_row": 2, "last_row": 40,
  "col_account": 1, "col_cur": 2, "net_income_account": "당기순이익"
 },
 "wtb_mc": {"sheet": "WMC", "first_row": 2, "last_row": 5, "col_account": 1, "col_cur": 2},
 "pl_tag_alias": {"대손상각비(환입)": "대손상각비"},
 "journal": {"file": "분개장.xlsx", "schedule": "전기말명세서.xlsx", "gate": "fail"}
}
```

| 키 | 필수 | 뜻 |
|---|---|---|
| `source_file` | 예 | 정산표 엑셀 |
| `meta.entity` | 예 | 회사 이름. 시트 머리에 찍힌다 |
| `meta.cur_end`, `meta.pri_end` | 예 | 당기말·전기말 (yyyy-mm-dd). 제1118호 기간 판정에 쓴다 |
| `meta.cur_period_label`, `meta.pri_period_label` | 아니오 | 공시 시트 머리의 기간 문구. **반기·분기면 전기도 같은 기간 표기** (예: 제20기 반기) |
| `meta.gaap` | 아니오 | 엔진이 쓰는 기준 `kifrs` / `kgaap`. `kifrs1118` 로 적으면 엔진도 제1118호 정책(직접법 줄은 법인세뿐)으로 돌므로 배분도 그 정책대로 태그해야 한다. `cf_run --basis` 가 이긴다 |
| `meta.basis` | 아니오 | 작성 기준 `kifrs` / `kifrs1118` / `kgaap`. `cf_run` 은 `--basis`, `inputs.회계정책.기준` 다음에 이것을, 그다음 `meta.gaap` 을 본다. `cf_wtb.py --basis kifrs1118` 은 `gaap: kifrs`, `basis: kifrs1118` 로 쓴다 |
| `meta.has_merger` | 아니오 | 합병·사업결합 승계가 있으면 `true` (승계 열을 연다) |
| `wtb_bs.sheet` | 예 | 재무상태표 시트 |
| `wtb_bs.first_row`, `last_row` | 예 | 계정 행의 처음과 끝 |
| `wtb_bs.col_account`, `col_cur`, `col_pri` | 예 | 계정명·당기말·전기말 열 번호 (A=1) |
| `wtb_bs.col_account_from` | 아니오 | 계정명이 여러 열에 걸쳐 있으면 그 첫 열 |
| `wtb_bs.cash_subtotal_row` | 권장 | 현금및현금성자산 소계 행. 없으면 현금 계정 행을 더한다 |
| `cash_accounts` | 아니오 | 사전에 없는 현금및현금성자산 계정 이름 목록 (예: `["기업자유예금", "CMA"]`). 이름이 정확히 같아야 한다. 예금처럼 보이는 이름인데 현금도 제외도 아닌 자산은 엔진이 잔여를 넣지 않고 멈춰 묻는다. 현금이면 여기에 적고, 현금이 아니면(단기금융상품 등) 배분 파일에 투자활동으로 적는다. `cf_wtb.py --cash-account 이름` 이 이 키를 써 준다 |
| `wtb_bs.section_rows` | 예 | 자산·부채·자본 구획이 시작하는 행. 계정의 자산·부채·자본은 **이 위치로** 정한다 |
| `wtb_bs.col_adj_dr`, `col_adj_cr` | 아니오 | 정산표에 수정분개 차변·대변 열이 있으면 |
| `wtb_pl.*` | 예 | 손익계산서. `net_income_account` 는 당기순이익 행의 계정명 |
| `wtb_mc` | 아니오 | 제조원가명세서. 주면 제조원가 감가상각비까지 손익 대사에 들어간다 |
| `pl_tag_alias` | 아니오 | 키트 사전이 붙이는 손익 태그를 회사 공시 항목명으로 접는다 |
| `journal.file` | 아니오 | 분개장. 주면 분개장 직접법 대사가 돈다 (`cf_journal.py` 머리말) |
| `journal.schedule` | 아니오 | 전기말 계정별잔액명세서 (거래처별 전기말 잔액) |
| `journal.rates` | 아니오 | 해외 종속기업 환율 `{"open": 9.92, "avg": 10, "close": 10}` |
| `journal.gate` | 아니오 | `fail`(기본) 이면 직접법·간접법 활동 합계가 다를 때 검증 실패 |
| `alloc_files` | 아니오 | `--alloc` 말고 늘 같이 읽을 배분 파일 목록 |
| `sheet_names` | 아니오 | 산출 시트 이름 바꾸기 `{"disclosure": ..., "check": ..., "notes": ...}` |
| `preserve_existing` | 아니오 | `true` 면 같은 이름의 기존 시트를 「(기존)」으로 살려 둔다 |

## 정산표 시트를 만들 때 지킬 것

- **잔액이 기초·기말 0 인데 기중 거래가 있는 계정도 행을 둔다.** 행이 없으면 배분할 자리가 없다
  (작업지시서 RULE-3). `cf_wtb.py --journal` 이 분개장에서 찾아 넣는다
- 총계·소계 행은 계정 행 범위 안에 두지 않는다. 수식으로 다른 행을 더하는 행은 소계로 보고 건너뛴다
- 차감계정(대손충당금·감가상각누계액)은 음수로 적는다. 부채·자본은 양수다
- 재무상태표에 「당기순이익(손실)」 행이 따로 있으면 그대로 둔다. 엔진이 당기순이익을 그 행에 붙인다
