# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

NOAH Document Auto-Generator — automates creation of inter-company business documents (PO, Transaction Statement, Proforma Invoice, Final Invoice, Order Confirmation) for RCK (Rotork Korea) → NOAH (Intercompany Factory) transactions. Data lives in Excel (`NOAH_SO_PO_DN.xlsx`) because the two ERP systems (D365 CE and D365 F&O) are not integrated.

**Language:** Python 3.11+ on Windows. **Key libs:** pandas, openpyxl (PO generation), xlwings (TS/PI/FI/OC — needs Excel COM for images/formulas), pytest.

## Commands

```bash
# Environment setup
conda create -n po-automate python=3.11 && conda activate po-automate
pip install -r requirements.txt

# Run document generation
python create_po.py ND-0001              # Single PO
python create_po.py ND-0001 --force      # Skip validation errors
python create_ts.py DND-2026-0001 --merge  # Merged transaction statement
python create_ts.py DND-2026-0001           # 생성 후 "이메일 발송?" y/N 확인 → y면 Outlook
python create_ts.py DND-2026-0001 --mail    # 확인 없이 바로 Outlook 창
python create_ts.py DND-2026-0001 --send    # 확인 없이 즉시 발송 (Outlook COM 환경만)
python create_ts.py DND-2026-0001 --no-mail # 묻지 않고 문서만 (배치용)
python create_ts.py --date 2026-08-06 --customer 씨앤케이  # 그날 그 거래처 출고분 → 메일 1통(첨부 N개)
python create_ts.py --date 2026-08-06                     # 그날 전체 → 거래처별 1통씩
python create_ts.py DND-2026-0742 DND-2026-0743 --one-mail # 명시 ID를 묶어 1통
python create_pi.py NO-0001              # Proforma invoice
python create_fi.py INV-2026-0001        # Final invoice — xlsx + PDF. INV 번호 한 건 = 인보이스 한 장 (DN_해외에서 그 번호를 넣은 행 전부)
python create_fi.py DNO-2026-0001        # 그 DN의 인보이스 전부 (INV 번호별). INV 번호가 없으면 Invoice No = DN_ID, 복수 RCK PO는 발주번호별 분리
python create_fi.py --po 26KPO00144     # 발주번호 기준 — 그 발주가 실린 인보이스 (INV 번호가 없으면 복수 DN 통합 1장)
python create_fi.py --po                # 사용 가능한 발주번호 목록 표시
python create_fi.py                     # DN_ID 목록 + INV 번호 현황
python create_oc.py SOO-2026-0001        # Order confirmation (생성 후 "이메일 발송?" y/N → 영문 메일)
python create_oc.py SOO-2026-0001 --mail    # 확인 없이 메일 초안
python create_oc.py SOO-2026-0001 --no-mail # 묻지 않고 문서만 (배치용)
python create_ci.py DNO-2026-0001        # Commercial invoice (라인별 HS CODE, SECTORIEL은 고객 코드로)
python create_pl.py DNO-2026-0001        # Packing list (동일)
python create_coo.py DNO-2026-0001       # Certificate of Origin — RCK 수출자 원산지 선언서, 제조 NOAH (xlsx + PDF)

# DN 출고기록 자동 입력 (출고리스트 → DN_국내)
python create_dn.py P08                   # 미리보기 → y/N → 워크북에 추가
python create_dn.py P08 --dry-run         # 미리보기 파일만 (워크북 안 건드림)
python create_dn.py P08 --yes             # 확인 없이 추가 (배치용)

# DB sync & snapshot
python sync_db.py                         # Excel → SQLite sync
python close_period.py 2026-01            # Monthly close (snapshot)
python close_period.py --undo 2026-01     # Undo last close
python close_period.py --list             # Snapshot history
python close_period.py --status           # Current status

# 데이터 정합성 검사 (DB 읽기 전용 — 0이어야 하는 것만)
python check_data.py                      # 콘솔 요약 + generated_check/정합성검사_결과.xlsx (매번 덮어씀, 문제 있으면 종료 코드 1)

# PO 매입대사
python reconcile_po.py P03                # 3월 대사 (대사결과 + AX_PO_매핑)
python reconcile_po.py P03 -v             # 상세 로그

# SO 매출대사
python reconcile_so.py P03                # 3월 매출대사 (AX vs NOAH DN)
python reconcile_so.py P03 -v             # 상세 로그

# 거래처 납기현황 회신 (미출고 조회)
python delivery_status.py 615-81-88675    # 생성 후 "이메일 발송?" y/N 확인 → y면 메일 초안
python delivery_status.py 엔이에스         # 거래처명 부분일치 (후보 여럿이면 목록 출력)
python delivery_status.py --list          # 미출고 잔량이 있는 거래처 목록
python delivery_status.py 615-81-88675 -a # 출고완료 포함 전체
python delivery_status.py 615-81-88675 --mail     # 확인 없이 메일 초안
python delivery_status.py 615-81-88675 --no-mail  # 묻지 않고 문서만 (배치용)

# Industry Code 대사 + Sector 검증
python reconcile_ind.py P03               # Industry code 채움 + Sector 검증
python reconcile_ind.py --sector-only     # Sector 검증만 (월 입력 불필요)
python reconcile_ind.py P03 -v            # 상세 로그

# AX Sales order book — IR + Item transaction으로 달마다 계산해 저장 (AX Table 50229처럼; 회계 오더북은 P01 Start·매핑·대조용)
python build_ax_orderbook.py P10                   # 저장소가 비었으면 P01~P10 기준선, 아니면 그 달 하나 → ax_orderbook/2026/P10/AX_오더북_2026_P10.xlsx + .html(Edge)
python build_ax_orderbook.py P11 --dry-run         # 계산·결과 파일(_미리보기)만 — 저장 안 함 (마감 전 추출본도 미리보기는 된다)
python build_ax_orderbook.py P10 --fx JPY=8.6157   # 마감월 환율 직접 입력 — fx_history.csv에 남는다 (다른 달: JPY=2026-09=8.6968)

# Dashboard
streamlit run dashboard.py                # Streamlit 대시보드
python dashboard_dist/build_portable_dashboard.py  # 배포 zip → dashboard_dist/NOAH_대시보드_배포.zip

# GUI (문서 8종 + 납기현황) / 콘솔 메뉴 / 사내 배포판 빌드
python noah_gui.py                        # tkinter GUI (개발 PC에서도 그대로 실행)
noah_menu.bat                             # 콘솔 메뉴 — [국내]/[해외] 문서 8종 + [데이터 입력] DN 출고기록 (동료 PC용 진입점, 개발 PC에서도 실행)
noah_menu.bat ts                          # 한 항목만 실행하고 복귀 (create_po.bat이 이렇게 위임한다)
python setup_data_path.py --print         # 메뉴가 쓰는 데이터 파일 경로 (--change 로 다시 지정)
python cli_dist/build_portable_gui.py     # 배포 zip 빌드 → cli_dist/NOAH_문서생성기_배포.zip (GUI + 콘솔 메뉴 동봉)

# Tests
pytest                                    # All tests
pytest --cov=po_generator                 # With coverage
pytest tests/test_create_po.py -v         # Single test file
pytest tests/test_create_po.py::test_name -v  # Single test
```

## Architecture

```
CLI entry points (create_po.py, create_ts.py, create_pi.py, create_fi.py, create_oc.py)
    ↓
Service layer (po_generator/services/document_service.py, finder_service.py)
    ↓
Generators (excel_generator.py=openpyxl, ts/pi/fi/oc_generator.py=xlwings)
    ↓
Shared: config.py (paths, constants, aliases), utils.py (data loading), validators.py

Data entry layer (문서 생성이 아니라 데이터 파일에 써 넣는 유일한 경로):
  create_dn.py → dn_recorder.py (계산, COM 없음) → dn_writer.py (xlwings 쓰기)

DB layer:
  sync_db.py → db_sync.py (Excel→SQLite, upsert+prune, FX 시트 언피벗) → db_schema.py (DDL + v_dn_revenue 뷰)
  close_period.py → snapshot.py (SnapshotEngine) → db_schema.py (snapshot tables)
                    snapshot.post_close_drift() ← dashboard.py ('정합성' 페이지 마감 후 변동 탭)
  sql/order_book.sql (이벤트 기반), sql/order_book_snapshot.sql (snapshot-based)
  check_data.py → integrity.py (CHECKS — 정합성 검사 8종) ← dashboard.py ('정합성' 페이지 검사 탭 · 'SO/DN 불일치' 카드가 같은 함수)

Reconciliation layer:
  reconcile_po.py → 3-source merge (Delivery + Internal PO + GRN) → 대사결과 + AX_PO_매핑
  reconcile_so.py → 2-source merge (AX Sales + NOAH DN) → 대사결과_SO (매출일 필터: 국내=출고일, 해외=선적일)
  reconcile_ind.py → Industry code 채움 (PO→SO 매핑) + SO Sector 검증 (마스터 Category 교차)
  po_reconciliation/{year}/{period}/ — PO input/output files per period (flat `{period}/` 도 자동 호환)
  so_reconciliation/{year}/{period}/ — SO input/output files per period
  ind_code_reconciliation/{year}/{period}/ — Industry code input/output files per period (sector_검증.xlsx은 루트)

AX orderbook (RCK AX 오더북을 IR + Item transaction으로 — AX Sales Order Book(Table 50229)처럼 달마다 계산해 저장):
  build_ax_orderbook.py → ax_orderbook.py (계산·차이 원인, COM·DB 없음) + ax_orderbook_store.py (ax_orderbook.db — 기간·Raw 행·청구 누계)
                          + ax_orderbook_report.py (결과 HTML — templates/ax_orderbook_report.html에 데이터·Plotly 엔진을 넣는다)
                          ← ax_orderbook/ (IR·IT export, 회계 오더북, fx_history.csv, 통화지정.csv)
```

**Data flow:** CLI → FinderService loads Excel data → validators check fields → generator fills template → output saved to `generated_*/` + history snapshot to `po_history/YYYY/M월/`.

### Key Design Patterns

- **Column Alias System** (`config.py: COLUMN_ALIASES`): Maps internal names to multiple possible Excel column headers. `resolve_column()` auto-detects actual names — critical for resilience to Excel schema changes. **별칭은 읽는 곳이 전부 그것을 써야 효과가 있다** — SO_해외 모델 번호가 2026-11-17에 `Model number` → `Model code`로 바뀌었을 때, CI·PL 정렬과 DN의 SO 보강이 열 이름을 따로 박아 두고 있어 별칭을 고쳐도 그곳만 남았다. 이름 변경은 조용하다: 모델 번호가 없어도 문서는 만들어져 11/20~11/30 OC 6장이 품목명만으로 만들어졌다. 그래서 SO_해외 로더가 모델 번호 열을 못 찾으면 경고하고, `tests/test_model_code.py`가 생성기 소스에 그 열 이름 리터럴이 없는지 감시한다.
- **Dual Library Strategy**: openpyxl for PO (fast, no image needs); xlwings for TS/PI/FI/OC (preserves images, formulas, COM-dependent).
- **Template Engine** (`template_engine.py`): Clones rows for multi-item orders, auto-adjusts SUM formulas after row insertion.
- **병합 셀에는 `rows.autofit()`이 먹지 않는다** (`excel_helpers.py`): 해외 문서 5종(OC·FI·PI·CI·PL)의 품목명 칸은 A:D 병합인데, Excel의 자동 맞춤은 **병합 셀을 측정에서 제외한다**. 105자 품목명에 `autofit()`을 부르면 높이가 15pt → **12.75pt로 오히려 줄면서 1줄로 잘린다** (2026-08-03 실측). 그래서 `autofit_merged_rows()`가 인쇄영역 밖 보조 열(Z)에 같은 텍스트를 넣고 Excel에게 재게 한 뒤 그 높이를 되쓴다. 보조 열 폭은 **문자 단위가 아니라 포인트로** 맞춘다 — 열마다 안쪽 여백이 붙어 A:D(198.00pt)와 같은 문자폭의 단일 열(186.75pt)이 11.25pt 어긋난다. COM 왕복은 배치가 원칙: 높이 되쓰기는 같은 높이 연속 구간당 1회, 행 삽입은 `insert_copied_rows`(일괄 Insert + 타일 Copy, 3회). **병합 셀은 넘친 텍스트를 옆 칸으로 흘리지도 않는다** — 경계에서 그냥 클립된다. OC·FI 헤더의 주소 칸(행별 A:E 병합 + 세로 G:I 병합)이 이 경우라, 값을 쓴 뒤 `layout_address_rows()`로 wrap + 행 높이를 확보한다 (2026-08-05 실측: 74자/81자 주소 클립. `tests/test_doc_layout.py`가 호출 여부 감시).
- **행을 복사해 삽입하면 일부 행이 병합을 잃는다** (`excel_helpers.py`): 48아이템 OC에서 삽입한 41행 중 6행의 A:D 병합이 사라져 품목명이 A열에 갇혀 5~7줄로 흘렀다 (2026-08-03 실측 — 이 결함은 행 높이 교정 이전부터 있었다). 그래서 병합 보장(`ensure_row_merges`)과 높이 교정은 늘 세트고, 5종 생성기는 값 채우기 직후 **복합 헬퍼 `layout_item_rows()` 하나만** 부른다 — 여섯 번째 문서가 한쪽만 부르는 실수를 원천 차단 (`tests/test_doc_layout.py`가 감시). 병합 범위 `ITEM_NAME_MERGED_COLS`(A:D)는 **excel_helpers 한 곳**에만 둔다 — 특히 CI와 PL은 선적서류라 늘 같이 첨부되어 나란히 읽히므로 줄 높이 규칙이 갈리면 바로 눈에 띈다. 예외는 라인별 HS 판(A:C, `ITEM_NAME_MERGED_COLS_HS`) 하나뿐인데, **그 값도 excel_helpers가 소유하고 고르는 것도 excel_helpers가 한다** — 호출부는 `hs_column=` 불리언만 넘긴다. 열 문자열을 인자로 열어 두면 CI만 A:C, PL은 A:D로 갈릴 수 있다 (`tests/test_doc_layout.py`가 생성기 소스에 `'ABC'`/`'ABCD'` 리터럴이 없는지까지 감시).
- **History as DB**: `po_history/YYYY/M월/YYYYMMDD_주문번호_고객명.xlsx` — one file per transaction enables duplicate detection without a database.
- **Result Pattern** (`services/result.py`): `DocumentResult` + `GenerationStatus` enum for structured operation outcomes. `history_saved` field tracks history persistence separately from generation success.
- **Output File Safety** (`cli_common.py`): Generated files auto-suffix on collision (`_1`, `_2`, ...) to prevent silent overwrites. Raises `FileExistsError` if 100+ collisions.
- **DB Sync Prune** (`db_sync.py`): Excel→SQLite sync includes prune step — rows deleted from Excel are also deleted from DB. Works even when sheet is completely empty. `--dry-run` connects to real DB and rollbacks for accurate diff simulation.
- **`_row_seq` in PK — 자연키는 유일하지 않다** (`db_schema.py: SYNC_SHEETS`): PO·DN 시트는 같은 문서·같은 라인을 **여러 행으로 나눠 적는다**(분할발주/분할출고). 그래서 PO는 `(PO_ID, SO_ID, Line item, _row_seq)`, DN은 `(DN_ID, SO_ID, Line item, _row_seq)`가 PK다. **PO의 SO_ID는 2026-11-17에 넣었다** — 발주 한 라인이 SO 여러 개를 묶으면(실측 `ND-0897` L1 = SO 7개) `(PO_ID, Line item)`이 같아 엑셀 행 순서 순번(위치)으로만 갈렸고, 행 일부가 다른 파일로 옮겨 가면(연도 분리) 순번이 밀려 남의 행을 덮는다. 분할출고 때 SO 라인도 나눠 적는 운영(2026-11~) 뒤로는 새 PO 행의 순번이 늘 1이다 — 순번은 옛 분할 행(2026년 18그룹) 때문에 남겨 둔다. `_row_seq`를 빼면 upsert가 뒤 행으로 앞 행을 덮어써 **매출·수량이 조용히 사라진다** (2026-07-30 실측: DN에서 18,656,000원 누락). 새 시트를 `SYNC_SHEETS`에 추가할 때 자연키 유일성을 실데이터로 확인할 것 — `SELECT COUNT(*)` vs `COUNT(DISTINCT 자연키)`. **반대로 SO·PMT는 자연키가 곧 PK라**(`_row_seq` 없음) 엑셀에 같은 키가 두 줄이면 같은 덮어쓰기가 난다 — 그래서 `db_sync._duplicate_pks()`가 시트를 쓰기 전에 PK 중복을 찾고, 있으면 그 동기화를 **에러로 멈춘다**(전체 ROLLBACK → DB는 직전 그대로, 화면에 키와 엑셀 행 번호). 실측: `ADV_2026-0062`가 동기화 41회 동안 서로 다른 두 입금에 쓰여 한쪽이 DB에 없었다(9/22 해소). DB엔 이미 덮인 뒤라 `check_data`로는 못 잡는다 — 동기화 시점에만 보인다.
- **PK Migration Logging** (`db_sync.py` + `sync_db.py`): PK 정의를 바꾸면 `migrate_pk_if_changed`가 기존 테이블을 `{table}_bak`으로 백업하고 재생성한다. 재적재는 전 행이 '신규'로 잡히므로 `SheetSyncResult.pk_migrated`를 보고 `_sync_log`에 **'재적재' 1건만** 남긴다 (수천 건의 가짜 '신규'가 변경 이력을 덮지 않게 — 재키잉 억제와 같은 취지).
- **Dashboard Error Visibility** (`dashboard.py`): Loader failures collected in `session_state` and displayed as `st.warning()` banner, distinguishing "no data" from "query failure".
- **Snapshot Engine** (`snapshot.py`): Monthly close → `ob_snapshot` freezes Ending, subsequent retroactive changes auto-detected as Variance. Sequential close enforced. `variance_amount`는 **환율 재평가분 + 소급 변경분 합산** (AX Order Book처럼 조정분 단일 컬럼).
- **Single Source for DN Revenue** (`db_schema.py: v_dn_revenue`): 매출 귀속월·선적월 환율 재환산·환율차를 뷰 한 곳에서 정의. Order Book 계열 6개 소비처(sql 4종 + `snapshot.py` + `dashboard.py`)가 모두 이 뷰를 읽는다.
- **`po_generator/__init__.py`는 비워 둔다**: 하위 모듈을 재export하면 `from po_generator.config import DB_FILE` 한 줄에도 패키지 `__init__`이 먼저 돌아 **pandas·openpyxl·xlwings(→COM)가 통째로 딸려온다**. 대시보드는 `config`·`db_schema`(표준 라이브러리만)와 `integrity`(+pandas)만 쓰므로, 비워 둔 덕에 배포판에서 Excel 라이브러리가 빠진다. `tests/test_dashboard_dist.py`가 앞의 세 파일의 최상위 import를 감시하고, `integrity`는 실제로 import해 `sys.modules`에 openpyxl·xlwings가 없는지 본다.
- **OneDrive로 공유하는 SQLite는 원본을 열지 않는다** (`dashboard.py: _db_snapshot`): DB는 `journal_mode=wal`이라 최신 커밋이 `-wal` 사이드카에 먼저 들어가는데, OneDrive는 본체와 사이드카를 **각각 따로** 동기화한다. 원본을 직접 열면 (1) 커밋이 빠진 상태를 보거나 (2) 읽기 잠금 때문에 OneDrive가 파일을 교체 못 해 **"충돌된 사본"** 이 생긴다 — 둘 다 "사람마다 숫자가 다르다"로 뒤늦게 드러난다. 그래서 백업 API로 일관된 사본을 떠서 그것만 읽고, 캐시 키가 `(경로, mtime, size)`라 원본이 갱신되면 자동으로 다시 뜬다. **사본 파일 이름에는 원본 경로의 해시를 넣는다** (`noah_data_{해시}.db`) — 이름이 하나로 고정돼 있던 시절, 다른 DB로 `_conn()`을 탄 프로세스가 같은 임시 파일을 덮어써 **떠 있던 대시보드가 남의 DB를 읽었다** (2026-11-13: 변형 테스트가 임시 DB로 이 경로를 타 `%TEMP%\noah_dashboard\noah_data.db`가 테스트 DB로 바뀌었고 화면은 "no such table: so_export" — 원본이 갱신될 때까지 계속됐을 것이다. `tests/test_dashboard.py: TestSnapshotIsolation`이 감시). 테스트는 `_conn` 자체를 임시 DB로 바꿔 스냅샷 경로를 타지 않게 한다. 발행 쪽은 `sync_db.py: checkpoint_wal()`이 `PRAGMA wal_checkpoint(TRUNCATE)`로 `-wal`을 비워 **단일 파일로 완결**시킨다. **단, 사본을 읽는 것은 읽기에 한한다 — 쓰기는 반드시 원본으로** (`dashboard.py: _write_conn`). 사본은 `os.replace()`로 **같은 경로를 통째로 갈아치우는** 일회용이라 거기 쓴 것은 다음 재복사(원본 갱신 또는 대시보드 재시작) 때 흔적 없이 사라진다 — 예외가 안 나므로 화면에서는 성공한 것처럼 보인다. 실제로 스냅샷 도입(2026-07-31) 직후부터 '확인 완료'(`_ack_so_change`)가 사본에 쓰이는 바람에 ack이 매번 증발했고, 눌러도 다음 실행에 같은 목록이 되돌아왔다 (2026-09-07 발각, 한 달간 조용히 유실). 쓰기 뒤에는 `wal_checkpoint(TRUNCATE)` + `_db_snapshot.clear()`로 사본을 다시 뜬다. `tests/test_dashboard.py: TestAckPersistence`가 감시.
- **대사 요약과 상세는 총액이 같아야 한다** (`reconcile_po.py: _build_excel_vs_ax`): `요약` 시트는 Service를 **잔차**(GRN 총액 − 국내 − 해외)로 잡으므로 AX 합계가 정의상 **GRN 총액**이고, 한 AX PO가 국내/해외 양쪽 키에 걸리면 **국내 우선**으로 한 버킷에만 귀속시킨다. `Excel_vs_AX` 상세도 같은 우선순위로 GRN을 **AX PO당 1행에만** 붙여야 한다 — 예전엔 AX PO로 outer merge해서, 같은 AX PO가 Product와 Service 양쪽에 있으면 GRN 1건이 두 행에 복제돼 AX 합계가 부풀었다 (2026-08 실측 `P024792`: 두 시트 Diff 총액이 2,530,020 어긋남). **두 시트가 어긋나면 사용자는 어느 쪽을 믿을지 알 수 없다.** 덧붙여 **같은 AX PO가 두 분류에 걸리는 것 자체가 AX PO 오타 신호**라 경고로 남긴다 (그 오타의 짝은 어느 Product 키에도 안 잡혀 Service 잔차로 숨는데, `_all_product_ax` 가드는 PO 시트에 존재하는 번호만 보므로 **오타 번호는 그 가드에 안 걸린다**). `tests/test_reconcile_po.py`가 감시.

### Configuration Split

- `config.py` — Project constants, paths, sheet names, column aliases, business rules (committed)
- `user_settings.py` — User-specific paths (DATA_FOLDER, OUTPUT_BASE_DIR), supplier info (git-ignored, copy from `user_settings.example.py`)
- `local_config.bat` — Local Python/conda path for batch wrapper (git-ignored)
- `noah_config.ini` — 배포판 경로 설정 (git-ignored, GUI 마법사가 생성). 우선순위는 `user_settings.py` → ini → 기본값이며, **user_settings.py에 이름이 있으면 값이 `None`이어도 그것이 최종값**이다 (`OUTPUT_BASE_DIR = None`을 ini가 덮어쓰면 개발 PC 출력 위치가 조용히 바뀌므로)
  - **배포판 출력(`output_base_dir`)은 각자 바탕화면 `NOAH 문서`** (`noah_gui.write_ini` — 데이터 파일은 공유 폴더에서 읽기만). 예전엔 출력도 공유 폴더(= 데이터 폴더)였는데 2026-11-30 동료 PC에서 발주서는 써지고 `po_history`만 Permission denied — 공유 폴더 쓰기 상태는 PC마다 갈린다. 노린 '전사 중복 발주 감지'도 개발 PC가 이력을 프로젝트 폴더에 쌓아 처음부터 동작하지 않았다. 예전 ini(출력 = 데이터 폴더)는 업데이트 때 `설치.bat`이 `setup_data_path.py --migrate-output`으로 옮긴다(설치는 ini를 보존한다). 출력 폴더는 `cli_common.generate_output_filename`이 상위까지 만든다 — 사람이 바탕화면 폴더를 지워도 첫 문서가 실패하지 않게

## Key Files

| File | Purpose |
|------|---------|
| `po_generator/config.py` | All constants, paths, sheet names (`SO_국내`, `PO_국내`, `DN_국내`...), column aliases |
| `po_generator/utils.py` | Data loading (`load_noah_po_lists`), value extraction, Excel injection prevention |
| `po_generator/validators.py` | Required field checks, ICO Unit > 0, delivery date validation |
| `po_generator/services/document_service.py` | Orchestrator: find → validate → generate → save |
| `po_generator/services/finder_service.py` | Order lookup across domestic/overseas sheets |
| `create_po.bat` | **대화형 메뉴 런처 (이름과 달리 PO 전용이 아니다)** — 문서 8종 + DB Sync·마감·정합성 검사·대사·AX 오더북([A])·대시보드·납기현황을 번호로 고르는 메뉴다(COO는 [8]이 DB Sync라 [O]). **문서 8종의 입력·실행 블록은 여기 없고 `noah_menu.bat`에 있다** — `call noah_menu.bat <키>`로 위임한다 (2026-09-14). DN 출고기록([N] → `dn`)도 동료 메뉴에 들어가면서 같이 옮겼다 (2026-12-02). CLI에 옵션을 추가하면 `noah_menu.bat`과 `noah_gui.py`에도 넣어야 사용자 눈에 보인다 — `create_ts.py`만 고치고 "CLI에 반영했다"고 한 적이 있다 (2026-08-07, `tasks/lessons.md`) |
| `noah_menu.bat` + `setup_data_path.py` | **동료 PC용 콘솔 메뉴** — [국내] PO·TS / [해외] PI·FI·OC·CI·PL·COO + [데이터 입력] DN 출고기록 [9] **만** (DB·마감·대사·AX 오더북·납기현황은 없다 — `tests/test_noah_menu.py`가 금지 목록으로 감시). DN 출고기록은 2026-12-02 사용자 요청으로 들어갔다 — 마스터 워크북에 쓰는 유일한 항목이라, `create_dn.py`가 미리보기 → y/N → 백업 순서와 '이 PC에서 열려 있으면 멈춤'을 지키고, **다른 PC에서 열어 둔 것은 알 수 없어** 메뉴 화면이 안내한다. **배치 파일은 CRLF여야 한다** (`.gitattributes`가 `*.bat eol=crlf`로 꺼낸다) — LF만 있으면 cmd가 한글 줄을 잘못 읽어 줄 조각을 명령으로 실행한다: `local_config.bat`(예시를 복사한 것)이 LF라 메뉴를 열 때마다 `'컬' is not recognized ...`가 떴다(2026-12-02 — 기능은 다음 줄에서 이어져 동작했다). 거래명세표·FI의 하위 메뉴까지 포함해 **문서 블록의 유일한 소유자**이고 `create_po.bat`이 `call noah_menu.bat ts`처럼 위임한다 — 블록이 두 메뉴에 있으면 옵션을 한쪽에만 넣는 실수가 반복된다. Python은 동봉 `python\`(배포판) → `local_config.bat`(개발 PC) 순. 데이터 파일은 첫 실행에 `setup_data_path.py`가 OneDrive에서 찾아 **최근 수정 순으로 전부** 보여주고 번호/Enter로 확정 → GUI와 **같은** `noah_config.ini`에 기록 (첫 BFS 결과만 쓰면 낡은 사본이 잡힌다 — 2026-09-14 실측 `문서\`의 8/7자 사본) (탐색·검증·쓰기는 `noah_gui`의 함수를 그대로 쓴다 — 규칙이 갈리면 두 진입점이 다른 파일을 본다). `--print`는 메뉴를 그릴 때마다 불리므로 tkinter(`noah_gui`, 0.6초)를 임포트하지 않는다. **`set /p` 메뉴는 파이프로 검증이 안 된다** — 환경변수로 답을 미리 넣고(`set /p`는 빈 입력이면 변수를 그대로 둔다) stdin을 NUL로 주면 분기가 재현된다 |
| `noah_gui.py` | tkinter GUI — 문서 8종 + 납기현황. 기존 `create_*.py`·`delivery_status.py`를 **자식 프로세스로 실행**하고 stdout을 로그 위젯에 흘린다(CLI 무수정, COM 격리). 데이터 파일 지정 마법사 포함. **DOC_TYPES에 항목을 추가하면 `build_portable_gui.APP_FILES`에도 넣어야 한다** — 안 그러면 배포판에서 그 버튼만 조용히 실패한다 (빌드 `verify()`와 `tests/test_noah_gui.py`가 대조) |
| `build_common.py` | 배포판 빌드 공통부 — 런타임 내려받기·핀 3자 대조·트리밍·BUILD_INFO·zip. 문서생성기와 대시보드 두 빌더가 공유한다 (복사하면 갈라지고, 그 갈라짐은 "한쪽만 낡은 pandas로 나간다"로 늦게 드러난다 — `mail_cli.py`와 같은 이유). **최상위는 상수·함수 정의만** |
| `cli_dist/build_portable_gui.py` | 문서생성기 배포판 — `build_common` 위에 이 배포판만의 것을 얹는다: `APP_FILES`(담을 것 — `noah_menu.bat`·`setup_data_path.py` 포함) · 런처/설치 스크립트 · `SHORTCUTS`(바탕화면 바로가기 2개: **콘솔 메뉴 `.bat`가 기본 이름** `NOAH 문서 생성기`, GUI `.vbs`는 `(창)` — 2026-11-26 사용자 결정. 바로가기 이름을 바꾸면 옛 이름을 `LEGACY_SHORTCUTS`에 넣는다 — 업데이트는 `SHORTCUTS`만 다시 만들어 옛 아이콘이 남는다) · `verify()`(`DOC_TYPES` 대조 + `cli_scripts()` 전수 `--help` 스모크 — `.py`만, `.bat`에 `--help`를 주면 메뉴가 뜨고 멈춘다). **모듈 최상위는 상수·함수 정의만** (테스트가 경로로 로드하며, 예외는 `build_common`을 찾는 sys.path 한 줄뿐) |
| `dashboard_dist/build_portable_dashboard.py` | 대시보드 배포판 — `dashboard.py`를 **무수정으로** 담고 `po_generator/`·`sql/`을 동봉한다. 예전 `build_dist.py`는 import를 문자열 치환해 standalone 파일을 만들었는데, import 한 줄이 바뀌자 패턴이 안 맞아 빌드가 죽었고 배포본이 4개월 낡았다 — 그래서 재작성을 아예 없앴다. `verify()`가 실제 DB 사본으로 **dashboard.py를 페이지마다 실행**하고(`PAGE_PROBE` = streamlit AppTest — 10페이지 + 테마 전환, 예외와 '일부 데이터 로드 실패' 배너를 실패로) 서버도 실제로 띄운다. **서버를 띄워 "/"를 받는 것은 스크립트 실행이 아니다**(정적 index.html — 스크립트는 브라우저가 웹소켓으로 붙어야 돈다): 그 검증만 있던 2026-07-31~11-30 동안 배포판은 첫 화면부터 죽어 있었다 — 트리밍이 plotly `package_data`를 통째로 지워 테마 토글의 `pio.templates.default`가 읽는 `templates/*.json`이 없었다. 그래서 plotly는 `templates/`를 남기고 `plotly.min.js`·`widgetbundle.js`·`datasets/`만 지운다. pyarrow는 flight/parquet/dataset/substrait를 잘라내되 `arrow_compute`는 남긴다 (streamlit이 로드한다 — 실측). **데이터 파일(noah_data.db)은 기동기가 첫 실행에 OneDrive에서 찾는다** — `dashboard_dist/_run_dashboard.py`(실파일, 빌드가 그대로 담는다 — 문자열로 찍던 시절엔 테스트할 수 없었다): ini가 가리키는 파일이 쓸 만하면 묻지 않고, 아니면 `po_generator/onedrive.py`(문서생성기 `noah_gui.find_data_files`와 **같은 탐색**)로 찾은 것 중 **가장 최근 갱신**을 보여 주고 [예] → ini 기록, 못 찾으면 공유 폴더 추가법 + 파일 대화상자. 대화상자는 MessageBoxW·win32gui(tkinter는 잘라냈다). 판정은 이름 + SQLite 헤더 + `_sync_meta` 테이블이고 **잠금 없이 읽는다**(`immutable=1` — OneDrive 폴더에 사이드카를 만들지 않는다). `설정.bat` = `--setup`(파일 대화상자 — 예전엔 메모장으로 ini를 손으로 적었다). 흐름은 `tests/test_dashboard_launcher.py`가 대화상자만 바꿔 끼워 돌린다 |
| `noah_config.ini` | 배포판 경로 설정 (git-ignored). GUI 마법사가 생성. `user_settings.py`가 있으면 그쪽이 우선 |
| `po_generator/hs_code.py` | SECTORIEL 라인별 HS CODE 판정 — 규칙 사다리(운임 → 모델번호 → 품목텍스트 → OS 제품군 → 미매칭)와 고객 제공 코드표. **COM 없는 순수 판정**이라 실데이터 전수로 테스트한다(`dn_recorder`/`dn_writer`를 가른 것과 같은 이유). 결과는 `_hs_code` **열**로 items_df에 붙는다 — 생성기가 Model number로 재정렬하므로 리스트로 넘기면 코드가 남의 품목에 붙는다(8자리 숫자라 눈으로 안 보인다). 새 스페어 코드는 `SPARE_HS_BY_MODEL`에 한 줄 |
| `po_generator/fi_invoice.py` | FI의 인보이스 단위(INV 번호) 판정 — 라인별 번호, 고른 라인(DN·발주)이 실린 인보이스 목록, 한 인보이스 검증(거래처·통화 하나), 헤더 번호(`FiReferences`: Invoice No·Customer PO·DN 번호), 넣을 번호 권하기(DN 번호를 따른다). **COM 없는 순수 판정**(`hs_code`와 같은 이유)이고 조회 서비스가 이것을 임포트하므로 xlwings를 끌어오면 안 된다. Excel 쪽은 `fi_generator`, 규칙은 아래 Business Rules |
| `po_generator/coo_generator.py` | 원산지증명서(COO) — **수출자(RCK) 원산지 선언서**(제조사 NOAH 명시)를 DN_해외 한 건에서 xlsx + PDF로. 값 정하기(`build_coo_lines`/`build_coo_header`)는 COM 없는 순수 함수, Excel 쪽은 값 쓰기·행 높이·**맺음 블록 한 장 유지**(`_keep_closing_block`). 셀 매핑은 `docs/TEMPLATE_MAPPINGS.md` COO 절, 규칙은 아래 Business Rules |
| `po_generator/mailer.py` | 고객 메일 발송 — 고객 마스터에서 수신자 조회, xlsx→PDF 변환, 2가지 백엔드(Outlook COM / `.eml` 초안). **첨부는 여러 장일 수 있다** — `as_paths()`가 단건/복수를 흡수하고 `export_pdfs()`가 Excel **1회 기동**으로 N장을 변환한다(8장 실측 24초; 장마다 띄우면 그 두 배). **조인키가 국내/해외로 갈린다**: `find_recipient()`는 사업자번호로 `Customer_국내`, `find_recipient_overseas()`는 고객코드로 `Customer_해외` — 둘 다 `_build_recipient()` 하나를 공유한다. **`auto` = 초안은 `.eml`(사용자 기본 메일 앱 — 새 Outlook 포함), 즉시 발송(--send)만 COM** — COM 초안은 항상 클래식 Outlook 창을 띄우므로 초안에 쓰지 않는다. `create_document_mail()`이 일반형이고 `create_ts_mail()`은 TS 상수를 넘기는 래퍼 — 제목/본문 템플릿·첨부형식·고정 CC·HTML 본문이 전부 인자 |
| `po_generator/mail_cli.py` | 메일 CLI 공통 배선 — `MailMode`/`MailOptions`/`resolve_mail_mode`/`add_mail_arguments`/`prepare_mail_options`/`confirm_recipient`(수신자 조회→표시→y/N 관문)/`collect_customer_po`/`format_mail_date`. `create_ts.py`·`delivery_status.py`·`create_oc.py`가 공유(복사하면 갈라지고, 그 갈라짐이 고객 발송 경로에서 터진다). 어느 마스터를 읽을지는 `MailOptions.loader`/`sheet_label` **짝**으로 주입 — 기본은 국내, OC만 해외. **`loader` 기본값에 함수를 박지 말 것**: 클래스 정의 시점에 굳어 모듈 속성 교체(테스트 monkeypatch)가 무시된다 |
| `docs/ARCHITECTURE.md` | Detailed system design and data flow diagrams |
| `docs/DATA_STRUCTURE_DESIGN.md` | Excel schema (8 sheets), Power Query setup |
| `docs/POWER_QUERY.md` | Power Query 수식, Power Pivot 관계 — 데이터 소스 구조 이해 시 참고 |
| `docs/ERP_CONCEPTS.md` | ERP 개념 학습 노트 — SO-PO 라인 매칭, BOM/Kit, 정규화 수준 비교 |
| `docs/CHANGELOG.md` | 버전별 변경 이력 |
| `docs/TEMPLATE_MAPPINGS.md` | Excel 템플릿 셀 매핑 — 템플릿/generator 수정 시 참고 |
| `docs/매입대사_가이드.md` | 운영자 관점 시각 가이드 — 데이터 흐름·합계 블록 해석·월별 액션 |
| `docs/원산지증명서_가이드.md` | COO **배경과 쓸 수 있는 조건** — 상의 COO(건별 비용) 대신 RCK 자체 선언서를 업체에 제안하려고 만들었다(NOAH는 인증수출자 아님). 양식 결정마다 그 배경에서 나온 이유, 상의 COO 항목 대응표, 보완 후보(인보이스 날짜·출항일·포장), 운영 순서. **COO 양식을 고치기 전에 읽을 것** |
| `docs/정합성검사_가이드.md` | 정합성 검사 운영 가이드 — 언제 돌리나·결과 읽는 법·검사별 고치는 법·동기화 키 중복 에러·**일부러 안 보는 것(측정 후 제외/보류 후보)**. '검사 목록' 표 = `CHECKS` (`tests/test_integrity.py`가 대조 — 검사를 더하면 표에도 한 줄) |
| `docs/AX오더북_가이드.md` | AX 오더북 **컨셉과 운영** — 왜 IR + IT인가(IR `Invoiced` = 출고, 청구는 IT에만), 저장 = 마감(Table 50229), 계산식과 Output = 청구 누계의 차이, 기준선만의 정의, 회계 파일의 쓰임, 환율, **매달 할 일**(추출 필터·폴더·메뉴), 결과·차이 읽는 법(차이도 항등식으로), 실측한 AX 동작, 검증·현재 상태. '차이 원인' 표 = `DIFF_CAUSES` 순서까지 (`tests/test_ax_orderbook.py`가 대조 — 원인을 더하면 표에도 한 줄) |
| `po_generator/snapshot.py` | SnapshotEngine — 월별 마감, Variance 추적. **`post_close_drift(conn)`** = 마지막 마감 스냅샷과 지금 데이터의 차이를 주문별로(읽기 전용) — 대시보드 '정합성 → 마감 후 변동' 탭의 원본. `take_snapshot`과 같은 `_ORDER_BOOK_BASE_SQL`·같은 키(SO, OS name, 납기)·같은 문턱으로 구해 SO로 합친다: `variance = d_input − d_output + rest`(마감월 수주 변동 / 마감월 매출 변동 / 이전 달·환율). 납기만 바뀐 주문은 키만 옮겨가 순액 0이라 빠진다(2026-10 마감 뒤 실측: 키 단위 112행 중 29주문). **`take_snapshot`과 코드를 나눠 쓰지 않는다** — 만들 당시 스냅샷 테스트가 하나도 없어 마감 경로를 건드리지 않았고, 대신 `tests/test_snapshot_drift.py`가 실제로 다음 달을 마감해 엔진이 적는 `variance_amount`·`variance_qty`와 원 단위로 맞춰 본다(마감 경로를 고치면 이 테스트부터). 다음 마감의 Variance **합계와는 다르다** — 엔진은 그 달 환율 재평가분을 같은 컬럼에 더한다. pandas 금지(대시보드 배포판이 싣는다 — `tests/test_dashboard_dist.py`) |
| `po_generator/db_schema.py` | SQLite DDL, snapshot tables (`ob_snapshot`, `ob_snapshot_meta`), `_sync_runs` + `_sync_log` v2 (record당 1행 + JSON, actor/host/sync_id/snapshot 포함), `fx(currency, ym, rate)`, **`v_dn_revenue`(라인 매출 산식) + `v_dn_by_month`(인식 필터+월별 합산) 뷰 = DN 매출의 단일 정의**. 뷰는 `sync_db.py`가 매번 DROP+CREATE로 갱신. `SYNC_LOG_CHANGE_TYPES`·`KNOWN_SYNC_SHEETS`도 여기가 소유 |
| `migrate_sync_log.py` | `sync_log.csv` → `_sync_log_legacy_v1` 전용 테이블 1회성 적재 (구 v1 형식; 운영 v2 `_sync_log`와 분리, 이후 `migrate_sync_log_v2.py`로 변환) |
| `migrate_sync_log_v2.py` | `_sync_log` v1 → v2 (record 단위 + JSON 압축, _sync_runs 메타 분리, snapshot 추가) |
| `sql/order_book.sql` | 이벤트 기반 Order Book SQL (Input/Output 이벤트 월만 행 생성, 재귀 CTE 없음). Output/Variance는 `v_dn_revenue` 뷰에서 온다 — **DN 산식을 여기서 다시 쓰지 말 것** (같은 산식이 sql 4종 + snapshot.py + dashboard.py 6곳에 복제돼 있던 걸 뷰로 모았다) |
| `sql/order_book_snapshot.sql` | 스냅샷 기반 Order Book SQL (마감 고정 + Variance) |
| `sql/order_book_variance.sql` | Variance 변동이유 분석 SQL (환율차이/판매가변경/수량변경/반올림 자동 분류, 납기변경 제외) |
| `dashboard.py` | Streamlit 대시보드 (10페이지: 오늘의현황/수주출고/제품/섹터/고객/발주커버리지/수익성/Order Book/정합성/동기화로그, **정합성 = 검사 탭(`integrity.run_checks` 그대로 — 검사를 더하면 화면에도 나온다, 사이드바 필터 미적용) + 마감 후 변동 탭(`snapshot.post_close_drift` + 마감 시각 이후 동기화 로그 드릴다운)**, Excel이 마지막 동기화보다 새로우면 사이드바·정합성 페이지에 안내(`integrity.excel_edited_after` — CLI와 같은 판정), PO미등록감지, PO확정지연, EXW미출고, 납기현황(DN qty매칭+PO EXW보충), 납기캘린더(선적예정 포함), 해외선적(Incoterms/운송방식별), 세금계산서미발행, Order Book 3탭, `_sync_log` 변경이력 조회). **이력 화면 세 곳의 판정은 순수 함수다** (`tests/test_dashboard_history.py`): (1) **미확인 단가/수량 변동 카드** — `(시트, SO, 동기화)`로 묶어 카드 하나·버튼 하나(`_group_so_changes`, `_ack_so_changes` = 한 트랜잭션, 전부 아니면 전무, 사유는 `_so_change_ack.note`). 단계(`_shipment_stage`)는 **지금 상태가 아니라 변경 시점 기준** — 고친 뒤 그 값으로 출고한 것은 평소 업무이고(실측 `SOD-2026-1102`), 무거운 것은 출고 뒤·마감 뒤에 고친 것이다(DN 단가가 SO를 XLOOKUP으로 따라가 이미 나간 문서와 갈린다). 매출 인식 여부·월은 `v_dn_revenue`에서 읽고, 마감 시각('T' 구분)과 동기화 시각(공백 구분)은 **맞춰서** 비교한다. 금액 영향은 그 변경이 안 건드린 쪽을 **그때 값**으로 잰다(뒤 변경의 '이전값'으로 복원 — 지금 값으로 재면 수량·단가가 차례로 바뀐 라인의 합이 틀린다). 감시 대상(수량·단가, Customer PO 동반 변경 제외)은 그대로다. (2) **탐색 탭 '주요 변경'**(`_major_changes`/`_is_major_change`) — 사람이 값을 고친 수정 + 삭제만. 빼는 것: 최초 입력(빈칸→값), 신규, 표기만 바뀐 것(`_same_value`), 자동 열(`_AUTO_COLUMNS` = 시트별 수식 열, **2026-11-13 워크북 실측 상수** — 낡으면 잡음이 보이는 쪽으로 틀린다), `Status`(단 Cancelled/Hold/Holding이 걸린 전환은 남긴다). **값을 지운 것(값→빈칸)은 남긴다**(해외 선적일 삭제 = 매출 인식 취소, 90일 15건). **DN의 Unit Price·Total Sales는 수식 열이지만 숨기지 않는다** — 드물고(90일 2건), 숨기면 값으로 덮어쓴 경우를 '단가 불일치' 검사의 문턱 아래에서 놓친다. 좁힌 `changes_json`은 `ensure_ascii=False`(화면의 컬럼명 검색이 한글을 부분 일치로 본다). 범위 프리셋 `_MAJOR_SCOPES`에 매입 수량·단가(ICO Unit)가 있다 — **매입단가는 알림이 아니라 보기**다(30일 128건 중 86건이 5~20%라 알림으로 켜면 묻힌다). (3) **주문 타임라인** — `resolve_related_ids`가 Customer PO·AX Project 번호(전체 일치)로도 찾고, 로그 대조는 `_pk_doc_ids`(PK에서 숫자 토큰 = 라인 번호·행 순번을 뺀 것 — 숫자 입력이 모든 문서의 그 번호 라인에 걸리던 것)로 한다. 삭제는 `_delete_kind`가 **지금 상태로** 문서째/행 삭제를 가른다(`SYNC_SHEETS`의 PK 첫 열). (4) **주문 흐름** (타임라인 검색 결과 맨 위, 2026-11-13 사용자 요청 "검색하면 인풋부터 아웃풋까지") — 단계 표시줄 6칸(수주 접수 → 수주 등록 = Input → 공장 발주 → 발주 확정 → 출고 → 매출 인식 = Output) + 타임라인 차트 + 라인별 진행. **시트에는 날짜가, 로그에는 "언제 그 상태가 됐나"가 있다** — 접수일·발주일·출고일은 시트 값, 등록일·Confirmed가 된 날은 로그에서 온다(시트에는 지금 Status만 있다). DB는 `load_order_facts(so_id)` 하나만 읽고(값 정리: 날짜 `YYYY-MM-DD`·엑셀 빈 날짜 1899년은 None·라인 `'2.0'` → 2) 판정은 순수 함수(`_order_journey`·`_journey_points`·`_journey_lines`·`_journey_gaps`). **Output은 출고가 아니라 매출 인식**이고 그 여부·월은 `v_dn_revenue`가 정한다 — 그래서 월합 거래처는 출고가 끝나도 Output이 '대기 · 세금계산서 미발행'이다(실측 `SOD-2026-1118`). 출고·인식은 **라인별 수량**으로 센다(한 라인의 초과 출고가 다른 라인의 미출고를 메우지 않게), 취소·보류 라인은 분모에서 뺀다. 로그에서 그 주문의 행을 고를 때 PO는 PK의 SO 번호로 고르고, SO 번호가 없는 **옛 형식**(2026-11-17 전 `(PO_ID, Line item, 순번)`)만 라인으로 대조한다(`_po_pk`·`_events_for_order`) — 옛 형식을 PO 번호로만 고르면 발주 하나가 SO 여러 개를 묶을 때 남의 라인이 섞인다. 화면은 전체 로그가 아니라 연관 ID로 이미 고른 행만 넘긴다(주문 하나에 5만 행을 두 번 훑으면 0.35초). 카드 제목은 5자 이내(Input/Output은 `tag`로 분리 — 좁은 카드에서 제목이 두 줄로 접히면 높이가 들쭉날쭉해진다). 실데이터 1,508주문 전수로 예외 0건 확인 |
| `reconcile_po.py` | PO 매입대사 — 공장 출고(Delivery) vs 회계 GRN 금액 비교. 출력: `대사결과_{period}.xlsx` (6시트), `AX_PO_매핑_{period}.xlsx` (Delivery+AX PO) |
| `reconcile_so.py` | SO 매출대사 — AX ERP 매출 vs NOAH DN 매출 비교 (국내=출고일, 해외=선적일 기준 월 필터 + FX 환율차이 자동 판별). 출력: `대사결과_SO_{period}.xlsx` (3시트: 대사/상세/범례) |
| `create_dn.py` + `po_generator/dn_recorder.py` / `dn_writer.py` | DN 출고기록 자동 입력 — 공장 출고리스트를 읽어 `DN_국내`에 추가. **문서를 만드는 게 아니라 마스터 워크북에 써 넣는 유일한 기능**이라 미리보기 → y/N → 백업 → 쓰기 순서다. 계산(`dn_recorder`)과 쓰기(`dn_writer`)를 나눈 건 계산을 COM 없이 테스트하기 위함. 출고리스트 폴더는 `config.PO_RECON_DIR`(프로젝트 폴더 `po_reconciliation` → 없으면 공유 데이터 폴더 안의 `noahAutomation\po_reconciliation`) — 배포판은 설치 폴더(%LOCALAPPDATA%)에서 돌아 예전처럼 `BASE_DIR` 아래만 보면 출고리스트를 찾을 수 없었다(2026-12-02 발견, `reconcile_po`도 같은 상수). 아래 Business Rules 참조 |
| `po_generator/delivery_list.py` | 공장 출고리스트(`2026리스트_RCK_Pxx.xlsx`) Delivery 시트 읽기 — **헤더를 예전 이름으로 맞춘다**. 공장이 만드는 파일이라 헤더가 예고 없이 바뀐다 (2026-11 P11: `JOB NO`→`수주번호`, `Customer`→`발주처`, `RCK ODER`→`발주번호`, `납품완료`→`납품 일자`, `계산서금액`→`납품된 항목 금액`, `AMOUNT`→`발주 총 금액`, `납품 예정일` 삭제). 읽는 곳이 둘(`dn_recorder`·`reconcile_po`)이라 여기 한 곳에서 맞추고, 그 뒤 코드·메시지·결과 파일(`AX_PO_매핑` 포함)은 예전 이름만 쓴다 — 지난 달 재실행도 그대로다. **새 양식의 `고객명`은 거래처가 아니다**(공장 입장의 고객 = 전 행 'RCK', 예전 `BUYER`) — 거래처는 `발주처`. 필요한 열이 없으면 `KeyError`가 아니라 찾은 이름과 시트의 실제 헤더를 보여 준다. 헤더가 또 바뀌면 `HEADER_ALIASES`에 한 줄 |
| `delivery_status.py` | 거래처 납기현황 회신 — 사업자번호로 `SO_국내` 미출고 조회 → `generated_ds/납기현황_*.xlsx` (납기현황/상세 2시트) → 메일 발송. **출고 여부는 시트 `Status`가 아니라 `DN_국내` 출고수량으로 직접 계산** (아래 Business Rules 참조) |
| `check_data.py` + `po_generator/integrity.py` | 데이터 정합성 검사 — **0이어야 하는 것만** 8종(과다출고·단가 불일치·SO에 없는 DN 라인·취소/보류 SO 라인의 DN·PO에 없는 SO·SO에 없는 PO·한 DN에 거래처 둘·환율 없는 외화 DN). 'PO에 없는 SO'는 **주문 단위**다 — PO는 부속·운임을 한 라인에 합쳐 적어 라인 단위로 보면 운임·부속 라인만 잔뜩 걸린다(실측 32라인). 검사 = `conn → 문제 행 DataFrame` 순수 함수 + 등록표 `CHECKS`이고, 대시보드 'SO/DN 불일치' 카드도 `integrity.so_dn_line_anomalies()`를 부른다 — **산식 사본 금지** (`tests/test_integrity.py`가 대시보드에 SQL이 다시 생기는지 감시). 작업 목록(세금계산서 미발행·PO 확정 지연 등)은 늘 몇 건씩 있어 넣지 않는다 — 섞으면 항상 빨갛다. 새 검사는 **실데이터에서 몇 건 걸리는지 먼저** 본다('DN 단가 0원'은 실측 12행이 전부 무상 라인이라 탈락). DB는 백업 API 메모리 사본으로 읽고, Excel이 마지막 동기화보다 새로우면 경고한다. 검사가 죽으면 0건이 아니라 `[실패]`. 결과 xlsx는 `generated_check/정합성검사_결과.xlsx` **하나를 매번 덮어쓴다 — 정상이어도** (문제 있을 때만 만들던 시절, 고치고 다시 돌리면 파일이 안 생겨 지난 '문제' 파일이 최신처럼 남았다 — 2026-10-13 사용자 보고). 언제·어느 데이터 결과인지는 요약 표 아래에 적는다. Excel에 열려 있으면 `PermissionError` → 경고. 메뉴는 `create_po.bat [V]`뿐 (동료 메뉴 금지 목록) |
| `reconcile_ind.py` | Industry Code 대사 — (1) Orderbook 빈 Industry code를 PO→SO 매핑으로 채움 → `ind_code_결과_{period}.xlsx`, (2) SO Sector vs 마스터 Category 교차 검증 → `sector_검증.xlsx`. `--sector-only`로 검증만 실행 가능 |
| `build_ax_orderbook.py` + `po_generator/ax_orderbook.py` + `ax_orderbook_store.py` | **AX Sales order book을 IR + Item transaction(IT)으로** — 회계팀 오더북 Raw 형식(NOAH Order_Book과 별개, RCK AX 쪽). **AX Sales Order Book(Table 50229 — Record info로 확인)처럼 달마다 계산해 저장**한다: 저장소 `ax_orderbook/ax_orderbook.db`(기간·Raw 행·청구 누계)가 비어 있으면 **기준선**(같은 IR·IT로 P01~마감월 한 번에 — NOAH 파워쿼리 Order_Book 컨셉, Start(P01) = **회계 P01 Start**), 그 뒤엔 **다음 달을 저장된 직전 End·청구 누계에서** 계산한다 — 지난 달은 안 바뀌고 그 사이의 청구·취소·단가/수량 변경은 그 달로 간다. 마지막 달(Open)만 다시 계산(AX Last calculated), 앞 달(Closed)·건너뛰기는 거부. 계산(`ax_orderbook`)과 저장(`ax_orderbook_store`)을 나눈 건 `dn_recorder`/`dn_writer`와 같은 이유. Input = IR 생성(KST) / **Output = 청구 누계(프로젝트|라인번호|품목번호) − 이미 인식한 누계**(기준선에선 출고월, 그 뒤엔 청구한 달 — 지난 마감 때 `Posted`였던 출고가 청구되면 그 달 Output, 청구 뒤 크레딧은 음수 Output) / End = 미출고 + **청구 전(`Posted`) 출고** / Variance = 차액(AX 정의). 키 = Project + Cost center + Prod/Dept(Revenue) — 매핑·Raw 속성은 회계 파일에서 배우고(다음 달 계산엔 지난 해 파일도 된다) 숫자는 IR·IT만. **추출 시점 점검**: IR·IT 추출일(파일 이름)이 다르거나 그 달이 끝나기 전이면 저장 거부(`--dry-run`은 계산만), 다음 달 7일 뒤면 경고(다음 달 청구가 이 달로 섞인다). **저장한 달의 End를 매긴 수주월 환율은 다음 달에도 같아야 한다** — `--fx`도 `fx_history.csv`에 남긴다(안 남겼더니 10월 JPY가 빠져 11월에 82-15517.001 가짜 Variance +1.1M). 실측 함정: **IR `Invoiced`는 청구가 아니라 출고됨**(청구 여부는 IT `Transaction status`에만), IT `Posted`는 **라인 합계로**(크레딧·반품 = 음수 Non-Invoiceable Posted로 상쇄 — 수량·금액 둘 다 남아야 청구 대기), `Adjusted` 제외, **라인번호 재사용**(1,902쌍) → 단가가 맞는 라인 + 출고일 이전 생성, IR `Net amount`는 **거래통화**(외화 거래처 목록 + `통화지정.csv`), `Created date`는 **UTC**(+9h), 환율은 Input·End = 수주월·Output = 인식월(**전월** 마감환율 파일 = 다음 달, 2025년 생성 외화 라인은 NOAH FX 시트에 그 달 열), 대상은 **키로 거르지 않는다**(예전엔 공식 Start 키만 보다 크레인 등 9.4M이 조용히 빠졌다). 회계와 갈리는 정의(기준선 안): 취소 주문은 처음부터 제외(회계는 취소한 달 Variance), 청구 날짜가 없어 출고월 인식. 결과 `차이_원인` 시트가 달·키별 차이를 원인(회계 조정, 부서·CC 귀속 차이, 청구 월, 취소, 수주 사후 변경, 기초 등)으로 가르고, `기간` 시트가 저장 기록(상태·방식·계산 시각·파일·추출일)이다. P10 실측: 프로젝트 99.7%(Output)/99.6%(End) 원 단위 일치, 같은 추출본으로 P10 다시 계산 = 기준선과 동일, P11 = Start가 P10 End 그대로·흐름 0. **추출은 IR = Show All + Created ≥ 01/01/2024, IT = Project date ≥ 01/01/2024, 마감 직후(다음 달 1~7일) 같은 날 한 쌍.** **결과는 엑셀과 같은 이름의 HTML도** (`ax_orderbook_report.py` + `templates/ax_orderbook_report.html`) — Edge에서 더블클릭으로 여는 인터랙티브 보고서(요약·오더북·차이 원인·출고 후 미청구·확인목록·정보 탭, 필터·드릴다운). 회사 PC라 서버도 CDN도 없이: 데이터(JSON, 반복 문자열은 사전으로)와 차트 엔진(설치된 plotly의 `get_plotlyjs()`)을 파일 안에 넣는다(P10 6.3MB). 필터가 모든 화면에 같이 걸리도록 JS가 키별 행에서 합계를 내고, 회계도 키별 행을 같이 넣어 필터한 회계 End·프로젝트 일치율을 JS가 낸다 — 파이썬 결과와 원 단위로 같은지 실제 브라우저로 확인했다. JSON 안의 `<`는 전부 `\u003c`(문자열이 `</script>`로 태그를 닫지 못하게). HTML 실패는 경고만(엑셀이 주 결과). **폴더**: 그 달 입력·결과는 `ax_orderbook/{연}/P{월}/`(IR·IT는 없으면 바로 아래 — 다른 달 폴더는 안 본다), 회계 오더북은 `ax_orderbook/` 아래 어디든 가장 새 것(`Old` 제외), 여러 달이 같이 쓰는 `ax_orderbook.db`·`fx_history.csv`·`통화지정.csv`는 바로 아래. 달 폴더에만 있으면 환율 이력은 바로 아래로 복사해 이어 쓰고 통화지정은 경고하고 쓴다 — 통화지정이 빠지면 82-17677.001 같은 외화 주문이 조용히 원화로 계산된다 (2026-11-03 사용자가 폴더를 달별로 정리하며 두 파일까지 P10으로 옮겼다). 메뉴는 `create_po.bat [A]`(미리보기/저장)뿐 — 동료 메뉴 금지 목록. 컨셉·매달 할 일은 `docs/AX오더북_가이드.md`, 설계·실측 이력은 `tasks/todo.md` 'AX 오더북' 절 |

## Business Rules

- Order numbers: `ND-*` = domestic, `NO-*` = overseas
- DN numbers: `DND-*` = domestic, `DNO-*` = overseas
- Validation blocks generation unless `--force`: missing required fields, ICO Unit ≤ 0, past delivery date
- Warnings (non-blocking): delivery within 7 days, duplicate order in history
- **출고 여부는 `SO_국내.Status`를 읽지 말고 `DN_국내` 출고수량으로 계산한다.** `Status`는 수기 입력이 아니라
  `XLOOKUP(..., SO_통합[출고완료])` 캐시라서 파워쿼리 새로고침 전에는 실제 출고와 어긋난다
  (2026-07-29 실측 29행). 판정식은 파워쿼리 `SO_통합[출고완료]`와 동일 —
  `출고수량 없음=미출고 / 주문-출고>0=부분 출고 / 출고일 없음=공장 출고 / 그 외=출고 완료`.
  시트 `Status`는 `Cancelled`/`Hold` 제외에만 쓴다 (취소 건은 DN이 영영 안 생겨 수량으로 구분 불가).
  `dashboard.py: load_so()`, `delivery_status.py`가 같은 규칙을 쓴다
- 고객 메일 발송(거래명세표·납기현황 공통): 수신자(To)는 `Customer_국내.사업자번호` 조인으로 결정.
  기본은 **수신자를 보여준 뒤 y/N 확인**(비대화형 실행은 자동 OFF — 배치가 프롬프트에서 멈추지 않게).
  메일 실패는 문서 생성 성공을 뒤엎지 않는다
  - 거래명세표: `DN_국내.Business registration number`로 조인, 고정 참조는 `TS_MAIL_CC`, 첨부 기본 PDF.
    고객이 섞인 `--merge` 문서는 발송 차단
  - **묶음 메일(`--date`/`--one-mail`)의 단위는 문서가 아니라 거래처다.** 하루에 한 거래처로
    여러 PO가 나가면(2026-08-06 씨앤케이 8건 실측) 문서는 DN별 1장 그대로 두고 메일만 한 통에
    첨부 N개로 묶는다. 묶는 키는 **정규화한 사업자번호** — 이름으로 묶으면 '(주)' 표기 차이로
    같은 거래처가 갈라지고, 사업자번호가 빈 건은 서로 묶지 않는다(모르는 것끼리 합치면 남의
    명세표가 붙는다). y/N 확인도 문서마다가 아니라 **메일마다** 한 번.
    `--merge`(문서를 합침)와 `--one-mail`(메일만 합침)은 동시 지정 불가
  - **한 문서에 두 거래처가 실리면 메일로 내보내지 않는다** (`create_ts.foreign_biz_numbers`).
    DN 번호를 재사용하면 한 DN에 두 SO가 들어가는데(실측: `DND-2026-0748` 씨앤케이+오토밸브,
    `DND-2026-0328` 코콘+한일전자) 그 문서엔 남의 품목·단가가 찍힌다. 묶음 실행에서는 그
    문서만 첨부에서 빼고 나머지는 그대로 보낸다 — 시트 수정은 사람 몫이라 경고로 남긴다
  - 납기현황: 조회 기준인 사업자번호를 그대로 사용(항상 단일 거래처라 섞임 없음), 고정 참조는 `DS_MAIL_CC`,
    첨부 기본 **xlsx**(고객이 정렬·가공해 보는 표라 원본이 쓸모 있다). 본문에 납기 표를 HTML로 싣는다
- **OC 메일은 해외 전용이고, 조인키가 사업자번호가 아니라 고객코드다.** `SO_해외`의
  `Business registration number` 컬럼에는 실제로 `C-0054` 같은 **고객코드**가 들어 있고
  (이름만 국내 시트와 같다), 이것이 `Customer_해외.C-code by 해외`와 맞물린다.
  주의: `Customer_해외`의 `고객코드` 컬럼은 **다른 값**(AX 번호)이라
  `COLUMN_ALIASES['customer_code']`에 별칭으로 넣으면 안 된다 — 앞 별칭이 없는 시트에서
  조용히 엉뚱한 컬럼으로 풀려 전 건이 미매칭된다. 본문은 **영문**이며 인사말(Dear
  {customer}) + 발주번호 확인 한 줄 + 자동발송 안내로 짧게 간다 — 안내문·서명 없음
  (2026-08-05 결정. 제목 `[Rotork Controls Korea] Order Confirmation - Your PO:
  {customer_po}`가 발신 조직을 밝힌다). 서명을 넣는 오버라이드라면 `{supplier}`(한글)가
  아니라 `{supplier_en}`. 첨부 기본 PDF, 고정 참조는 `OC_MAIL_CC`.
  나머지 규약(수신자 확인 후 y/N, 비대화형 자동 OFF, 메일 실패가 문서 생성을 뒤엎지 않음)은
  거래명세표와 동일하다
- **CI·PL의 HS CODE는 라인별로 찍는다 — 거래처 불문** (2026-09-04 양식 통일 지시).
  원래는 문서당 하나(`H12`/`I12`)였는데, SECTORIEL이 자기네 수입통관 코드를 라인마다
  요구하면서 판이 둘로 갈렸다. 갈래가 둘이면 "이 문서는 어느 규칙이지"를 매번 따져야
  하므로 하나로 합쳤다 — 모든 CI/PL이 D열에 라인별 HS를 싣고 헤더는 비운다.
  - 거래처 고유 코드를 받지 않은 문서는 **우리 수출신고 코드**(`config.DEFAULT_HS_CODE`
    = `8481.90.0000`, 헤더에 박혀 있던 값 그대로)를 물품 줄에 일괄로 넣는다.
    **운임 줄은 여기서도 비운다** — 물품이 아니라 HS가 애초에 없다
  - 표기가 문서마다 다른 게 정상이다: 기본값은 10자리 점 구분(우리 관세청 신고 형식),
    SECTORIEL 코드는 8자리(EU 형식). D 폭은 그 문서에 실릴 **가장 긴 코드**로 잰다
- **SECTORIEL의 CI·PL·COO는 고객 코드로 한 장만 낸다** (`config.HS_LINE_CUSTOMERS`,
  고객명 부분일치). 양식은 같고 D열 값만 기본값 대신 고객 코드다. 파일명도 `CI_*`/`PL_*`
  그대로. 처음엔(2026-09-02) 수출신고용 + 고객 제출용(`CI-HS_*`/`PL-HS_*`) 2장씩이었는데
  2026-11-06 사용자 지시로 고객 코드판 하나로 줄였다. 어느 코드를 쓸지는
  `document_service._attach_hs_codes()` **한 곳**이 정한다 — CI·PL·COO는 같은 봉투에 들어가
  서로 다른 코드를 주장하면 안 된다. 판정은 `hs_code.py`가 소유하고
  **우선순위가 곧 안전장치**다 — 운임 → 모델번호 → 품목텍스트 → OS 제품군 → 미매칭:
  - **운임(`FEDEX COST` 등)은 HS가 없는 것이 정상**이라 빈칸이고 **경고 대상도 아니다**.
    실측 3줄의 `OS name`이 `Noah NA`/`SA`/`Electric Spares`로 제각각 찍혀 있어,
    OS를 먼저 보면 **운임에 액추에이터 세번이 붙는다**
  - `OS name`은 '이 라인에 실린 물건'이 아니라 '이 주문 라인의 제품군'이라 **폴백**이다
    (운임에서 이미 거짓말했다). 액추에이터에 딸려 나가는 히터·핸들휠은 별도 세번이므로
    품목텍스트를 먼저 본다. 순서를 바꿔도 실데이터 200줄 결과는 동일 — 공짜 안전장치
  - **SR도 액추에이터**(85013100)다. SR05/SR10/SR30은 스프링리턴 본체고, 고객 표의
    'Governor for SR'은 SR용 부품이다. 덤으로 `OS name` 오타(SA05X가 SR, SR03이 SA)가
    무해해진다
  - **모르는 것은 추측하지 않는다** — 빈칸 + 생성 시 경고(품목명·모델번호 나열).
    2026년 실적에선 전기모터(980737/980739)와 스템커버(980800)가 여기 걸린다.
    코드를 받으면 `SPARE_HS_BY_MODEL`에 한 줄 추가
  - `OS name` 컬럼 자체가 없으면(SO 조인 실패) **문서를 아예 만들지 않는다** — 한 줄
    미지정과 전 행 빈칸은 다른 사건이다. 이때는 경고가 아니라 오류로 보고한다.
    수출신고 기본값으로 메우지도 않는다 — 고객이 받기로 한 코드가 아니다
- **CI/PL 양식은 템플릿 파일이 소유한다** (2026-09-07). 품목명 병합이 `A:C`이고 `D18`이
  `HS CODE`이며 문서 단위 HS(`H12`/`I12`)는 **비어 있다** — 한 장이 서로 다른 두 HS를
  주장하면 통관에서 어느 쪽을 믿을지 알 수 없다. 구 양식은 `templates/Old/`에 있다.
  생성기는 값만 쓰고, 값 쓰기 전에 `excel_helpers.assert_hs_template()`으로 **구 양식
  혼입을 막는다** — 구 양식이면 D에 쓴 코드가 병합 셀에 삼켜져 조용히 사라진다.
  같은 이유로 `layout_item_rows(hs_column=...)`는 **데이터가 아니라 템플릿을 따라간다**
  (CI/PL은 무조건 `True`) — `_hs_code` 유무로 정하면 그 열이 빠진 경로에서 `A:D`로
  재병합해 HS 열을 삼킨다.
  (예전엔 `apply_hs_layout()`이 생성할 때마다 임시 사본을 고쳤다. 판이 둘일 때는 템플릿을
  복제하면 갈라지니 그럴 만했는데, 양식이 하나로 통일되면서 근거가 사라졌다.)
  **아래 폭 이야기는 왜 템플릿이 지금 모양인지의 근거다** — 템플릿을 손볼 때 지킬 것.
  **품목명 폭(A:C)은 구 양식 A:D와 같고, 나머지 열은 한 칸도 건드리지 않았다.**
  그냥 떼면 200줄이 406 → 505줄(+24%)로 늘어 쪽수가 늘어난다(실측).
  폭 숫자는 코드에 박지 않는다: COM `ColumnWidth`와 파일의 width가 열 패딩(0.83자)만큼
  다르고, 병합 칸은 걸친 열 수만큼 패딩이 더 붙는다 — **시트를 재서** 맞춘다.
  **초과분(약 12자)은 인쇄 배율(`FitToPagesWide=1` → 실측 89%)로 흡수한다.**
  오른쪽 블록에서 폭을 걷어 보려다 두 번 사고가 났다: 폭 비례로 걷으면 헤더가 긴 열이
  잘리고(`Quantity`→`Quantit`, `Gross Weight` 2줄 클립), 열마다 자동 맞춤을 시키면
  **값을 쓰기 전이라** `PO No.`가 헤더 기준으로 줄어 긴 고객 PO가 잘렸다(반대로 위 헤더의
  `G16`은 복수 PO 결합이라 G를 89자로 부풀렸다). 짜낼 수 있는 건 3~5자인데 필요한 건
  12자라 얻는 것도 없었다. 배율로 흡수하면 열 폭이 그대로라 **줄바꿈·행 높이가 원래
  서식과 완전히 같다** (실측: 36행 높이 합 1090.05pt 동일)
- **COO(원산지증명서)는 수출자(RCK) 원산지 선언서다 — 생산 공장 NOAH를 Manufacturer로 밝힌다**
  (2026-10-14 사용자 결정 — 샘플은 Bifold 'Certificate of Country of Origin'). 자체 선언이라 서류 세트
  (CI·PL·COO)의 판매자·서명자를 RCK로 맞추고, CI와 같은 RCK 서명 이미지로 완성본 PDF를 낸다. 수출자가
  생산자가 아니므로 **NOAH가 RCK에 원산지확인서(건별 또는 포괄)로 원산지를 보증**해 줘야 하고 RCK가 보관한다
  (처음엔 NOAH 발행으로 만들었다가 바꿨다). 회사 정보·선언문·서명은 **템플릿 고정 텍스트**이고, 선언문은
  샘플 문구 그대로다 — FTA식 '5년 보관' 같은 약속 문구를 더하지 않는다.
  **배경**: 상공회의소 COO를 건별 비용으로 받는 대신 이 자체 선언서를 업체에 제안하는 것이다 — 업체가 받아 줘야
  쓸 수 있고, 양식은 업체가 늘 받던 상의 COO의 정보를 담는 방향으로 고친다 (`docs/원산지증명서_가이드.md`).
  - **표는 `No.`(1부터 순번) + `Customer PO`다 — SO 라인 번호를 찍지 않는다** (2026-10-14 사용자 결정).
    업체가 아는 번호이고 CI의 PO No.와 같다. SO `Line item`은 고객 PO 라인과 다른 **우리 번호**라 Customer PO와
    짝지으면 거짓말이 된다 — 실측: Watergates PO `WGDBS2601233`을 SO 5개로 받아 `DNO-2026-0020`에
    'PO / Line 1'이 다섯 번 나온다. 정렬은 Customer PO → SO → SO 라인, 우리 SO 번호는 헤더 `Order No.`에 남는다
  - **운임 줄은 싣지 않는다** (`hs_code.is_non_goods` — CI의 HS 빈칸 판정과 같은 함수). 수량을 못 읽으면
    1로 메우지 않고 멈춘다 — 증명서에 추정치를 찍지 않는다
  - HS는 CI·PL과 같은 판단(`_attach_hs_codes` — 기본 = `DEFAULT_HS_CODE`, SECTORIEL = 고객 코드). 같이
    제출되는 CI와 코드가 맞아야 한다. `OS name`이 없으면 만들지 않는다(CI·PL과 같은 판단)
  - 출력은 **xlsx + PDF 둘 다** (PDF = 보낼 본, xlsx = 손볼 원본). PDF 변환이 실패하면 xlsx는 남기고 실패로 집계
  - **맺음 블록(Total~서명)은 한 장에 모은다** — 자동 나누기가 그 안에 걸리면 마지막 품목 행 앞에 수동
    나누기. 이게 먹으려면 인쇄가 **폭만 1장·높이 자동**이어야 한다(높이까지 고정하면 수동 나누기 무시, 100% 고정은
    프린터마다 Qty 열이 다음 장으로 밀림 — doPDF 실측). 그리고 **페이지 나누기는 빈 Book1 없이 띄운 Excel에서만
    믿을 수 있다** — `xlwings_app_context()` 기본(Book1 있음)은 같은 파일을 1쪽으로, Book1 없으면 2쪽(= 실제 PDF)으로
    나눴다. 또 `HPageBreaks`의 **첫 열거는 부분 결과**라([] → [47]) 두 번 같을 때까지 읽는다 (`read_page_breaks`)
  - 템플릿 기본(Normal) 글꼴은 Arial 10 — 빈 칸 글꼴이 행 높이 하한이라, 테마 글꼴(한글 Excel에서 맑은 고딕 11)이면
    헤더 행이 전부 18.5pt로 부푼다
- **FI의 Invoice No는 DN 번호가 아니라 INV 번호다 — `DN_해외`에서 같은 번호를 넣은 행 전부가 인보이스 한 장**
  (2026-11-11 사용자 요청, `fi_invoice.py`). DN 하나에 PO가 여럿이면 FI를 발주번호별로 나눠 내는데 그 전부에 같은
  DN 번호가 찍혀, 업체 AP가 서로 다른 청구를 같은 번호로 받았다 (실측 DN 215건 중 39건, `DNO-2026-0020`은 9장).
  - **INV 번호가 단위이고 DN·발주번호는 입구다** — `create_fi.py`에 INV·DN_ID·`--po` 어느 것을 넣어도 같은 번호는
    같은 문서가 나온다(다른 DN에 있는 행까지 실린다). 그래서 묶는 방법은 코드가 아니라 **번호를 어떻게 넣느냐**다:
    한 Customer PO를 SO 여러 개로 받은 건(`DNO-2026-0020`의 `WGDBS2601233` = SO 5개)에 같은 번호를 넣으면 한 장
  - **번호는 사람이 시트에 값으로 넣는다** (`INV-2026-0001` 형식, 컬럼은 `DN_해외.INV_ID` —
    `COLUMN_ALIASES['invoice_no']`).
    수식으로 매기면 행 추가·정렬 때 이미 발행한 번호가 바뀌고, 코드가 매기려면 마스터에 써야 한다(그 경로는
    `create_dn.py` 하나뿐). 코드는 읽고 검증하고 **넣을 번호를 권하기만** 한다
  - **INV 번호는 DN 번호를 따른다** (2026-11-11 사용자 결정): `DNO-2026-0215` → `INV-2026-0215`, Customer PO가
    여럿인 선적은 시트에 나온 순서대로 `-1`, `-2`… (`DNO-2026-0191` → `INV-2026-0191-1` = 8124708,
    `-2` = 8125704). 권장 번호도 이 규칙으로 낸다(`suggest_invoice_numbers`) — '가장 큰 번호 + 1'로 권하면
    어긋난다(0191만 번호가 있을 때 `DNO-2026-0215`에 0192를 권했다)
  - **INV가 빈 DN은 예전 그대로** (Invoice No = DN_ID, 복수 RCK PO는 발주번호별 분리) — 이미 DN 번호로 나간 지난
    건을 다시 뽑아도 번호가 바뀌지 않는다. 이 경로로 나갈 때는 **늘 알린다**(단일 PO 포함, 복수 PO면 '같은
    번호로 N장') — 알림에 **읽은 파일의 저장 시각**과 권장 번호를 싣는다. 도구는 저장된 파일을 읽으므로 Excel에
    번호를 넣고 저장하기 전에 돌리면 번호가 없는 것으로 읽힌다 (2026-11-11 실사용: 14:18 생성·14:21 저장 →
    "DNO로 나오네". 코드 문제가 아니라 순서 문제인데, 알림이 없으면 구분이 안 된다)
  - **만들지 않는 경우**: 한 DN(또는 발주)에 INV가 일부 라인에만 있을 때(빈 라인이 청구에서 빠진다), 한 INV에
    거래처나 통화가 둘일 때(손으로 넣다 보니 같은 번호가 남의 행에 들어간다 — 거래명세표의 '한 DN에 두 거래처'와
    같은 사고), INV가 있는 라인을 DN 번호로 내려 할 때(같은 청구가 번호 둘로 — 서비스가 막는다)
  - **별칭에 `RCK Inv no.`·`NOAH Inv no.`를 넣지 말 것** — 같은 시트의 다른 컬럼이다. 앞쪽은 1~3월에만 쓰인 다른
    체계의 값(`KR26-AD04` …)이고 뒤쪽은 공장 → RCK 인보이스 번호라, 별칭으로 풀리면 지난 건을 다시 뽑을 때 그 값이
    Invoice No로 찍힌다 (`tests/test_fi_invoice_no.py`가 감시)
  - **FI에는 DN 번호를 `Delivery Note No.`로 따로 싣는다** (템플릿 A9/C9). CI·PL·COO는 선적 단위 서류라 계속
    DN 번호로 나가므로, 업체가 청구서와 선적서류를 이을 단서가 이 칸뿐이다. 양식은 템플릿이 소유하고 생성기는
    값 쓰기 전에 라벨을 확인한다(구 양식 혼입 차단)
  - **한 INV에 Customer PO가 여럿이면 한 장에 다 실리고 경고한다** — 헤더에 PO 전부와 PO 일자를 같은 순서로
    싣는다(C7·C8, `layout_merged_lines`가 줄바꿈 + 행 높이. '셀에 맞춤'으로 줄이면 PO 5개가 4pt 남짓으로 찍힌다 —
    `DNO-2026-0020` 실측). 다만 **품목 표에는 PO 열이 없어 어느 줄이 어느 PO인지 문서만으로는 알 수 없다**
  - **복수 PO 선적은 Customer PO별로 번호를 나눠 넣는다** (2026-11-11 사용자 결정 — 한 장에 묶지 않는다).
    그래서 위 경고는 '나누는 것을 잊었다'는 신호다. 단위는 RCK PO가 아니라 **Customer PO** — 업체 AP가 아는
    번호이고, 한 발주를 SO 여러 개로 받은 건(`WGDBS2601233`)이 한 장이 된다. 번호는 접미사(`-1`, `-2`)로 나눈다.
    **지난 선적은 `INV_ID`를 비워 두고 새 건부터 넣는다** (사용자가 처음엔 전 행을 DN당 하나로 채웠다가 비우고
    `DNO-2026-0191`부터 시작했다) — 비어 있는 지난 건은 예전처럼 DN 번호로 나온다
- **거래명세표에 `SO_국내.Remarks`(호선명·현장명)를 모든 거래처에 표기한다 — 내부 메모는 `SO_국내.Comment`**
  (2026-11-03 사용자 결정). 원래는 Remarks에 내부 메모가 섞여 있어 조선 기자재 거래처 등 지정 6곳만
  표기했는데(`TS_PO_REMARK_CUSTOMERS`, 2026-08-25~11-03), 사용자가 내부용 `Comment` 컬럼을 따로 만들어
  거래처 목록을 없앴다. **그래서 Remarks = 고객에게 보이는 칸**이다 — 새 문서·코드에서 Remarks를
  내부 메모 자리로 쓰지 말 것. `Comment`가 거래명세표에 안 실리는 건 `load_dn_data()`가 SO 컬럼을
  명시 목록으로만 가져오기 때문이다 (`tests/test_ts_generator.py`가 감시). Remarks는 두 군데 찍힌다:
  (1) 하단 PO No.에 발주번호별 괄호 병기 `SCT2605-134 (한화-H4394, ...)`,
  (2) 본문 아이템 행의 비고(C열)에 행별 Remarks — 한 문서에 배가 여럿이면(실측
  DND-2026-0790: 12행에 3척) 하단 나열만으로는 어느 행이 어느 배인지 모른다.
  비고 우선순위는 월합 행별 PO > '선수금' > Remarks (`build_row_remark` — 기존 표기를
  밀어내지 않는다).
  **'Remarks'라는 이름이 시트마다 뜻이 다르다** — DN_국내 것은 월합 세금계산서 문구라,
  `load_dn_data()`가 SO 쪽을 `SO Remarks`로 개명해 병합하고 `ts_generator.build_po_cell_text()`가
  경로별 컬럼(DN=`SO Remarks`, 선수금=`Remarks`)을 명시로 고른다. 컬럼 유무로 추측하면
  월합 문구가 발주번호 옆에 샌다 (`tests/test_ts_generator.py`가 감시)
- **거래명세표 품명 = `SO_국내.Model code`(고객 품번) + 품목명** (2026-11-04 사용자 요청, 첫 사례 에스제이브이
  `SOD-2026-1139`). 품번이 빈 행은 품목명만 (`ts_generator.build_item_description`). Model code는 **`dtype=str`로**
  읽고(빈칸 섞인 숫자 열이라 float → `.0`), **별칭 키 `model_code`로 찾지 않는다** — 그 별칭 목록의
  `AX Project number`가 Model code 없는 경로(ADV 아이템은 SO 행 전체)에서 품명 앞에 찍힌다
- **Order Book Output = 매출 인식 기준**이다 (출고 기준이 아니다) — `AX_매출대사`와 동일 산식.
  국내 = 세금계산서 발행월(미발행이면 **미인식 = Backlog 잔류**), 해외 = 선적월 + 선적월 환율 재환산.
  환율 재평가분은 `Value_Variance_amount`로 빠져 **Ending은 재환산 도입 전과 동일** —
  "Ending ≠ 0 = SO-DN 금액 불일치" 진단이 환율 노이즈에 오염되지 않는다.
  결과: `Period` 필터 → `SUM(Value_Output_amount)` = `AX_매출대사` 같은 월 합계.
  **Backlog는 "미출고"가 아니라 "미인식" 물량** — 물류상 미출고는 대시보드 `납기현황`/`EXW미출고`.
  N/A·선수금 폴백 사다리, 환율 결측 폴백 등 정확한 산식은 `v_dn_revenue`/`v_dn_by_month` 뷰
  (db_schema.py)와 `docs/POWER_QUERY.md`(Order_Book)가 소유한다 — 산문 사본을 늘리지 말 것
- **DN 출고기록 자동 입력의 라인/수량은 `PO_국내.Status`가 정한다** (`create_dn.py`).
  출고리스트는 "어느 주문이 언제 나갔는지"만 알려주고 **어느 라인이 몇 개인지는 없다**.
  `Status = Invoiced P{XX}`가 공장이 그 달에 계산서를 끊은 라인 = 출고된 라인이다.
      pending = 이 SO의 PO 라인 중 Status ∉ {Invoiced P01..P{XX}, Cancelled}
      pending 없음 → `SO_국내` 전 라인의 잔량 (= Item qty − 그 출고일 **이전** DN 누계)
      pending 있음 → `PO_국내` Invoiced P{XX} 라인의 Item qty 그대로
  **PO만 보면 안 된다** — PO는 부속을 1라인에 합쳐 적는다(`SA09X-MA + ADAPTER`,
  `NA015 (...) / 부싱가공`). SO 2라인이 PO 1라인이라 PO 기준으로만 뽑으면 부속이 통째로
  빠진다(2026-03~08 실측 6건, 최대 360,000원). 반대로 `Cancelled`를 안 빼면 취소분이
  출고로 잡힌다(같은 기간 2건). 출고일은 출고리스트 `납품완료`, DN_ID는 출고리스트 1행당 1개.
- **DN 라인은 `SO_국내`에 살아 있는 라인만이다** — PO를 그대로 옮기면 안 된다.
  **DN은 매출 장부**라서 담을 수 있는 건 실제로 판 것뿐인데, PO에는 그렇지 않은 것이 섞인다:
  - **SO에 없는 PO 라인** = 매입만 발생 (`dn_recorder.sales_only`).
    외주 가공비 같은 것 — 2026-05 `SOD-2026-0188` L4 'De-cluch Gear Box Bushing 하부 가공'
    450,000원 (PO 4라인 / SO 3라인)
  - **SO Status가 `Cancelled`/`Hold`인 라인** (`config.EXCLUDED_SO_STATUSES`).
    판매가 취소돼도 공장은 이미 만든 것을 계산서로 넘기기도 한다 — 2026-07
    `SOD-2026-0364` L5는 SO가 `Cancelled`인데 PO L5 'IP66 TEST 시료 값'은
    `Invoiced P07` 1,000,000원. `SO_국내.Status`는 파워쿼리 캐시라 출고 여부 판정에는
    쓰면 안 되지만 **취소/보류만은 이 컬럼으로만 알 수 있다**(취소 건은 DN이 영영 안 생겨
    수량으로 구분 불가). 같은 상수를 `delivery_status.py`도 쓴다

  둘 다 실데이터 불변식이다: DN 1,431행 중 SO에 없는 라인 **0건**,
  SO Cancelled 44라인 중 DN에 있는 것 **0건**.
  단, **금액 대조에서는 두 라인 다 살려 둔다** — 공장은 그것까지 계산서를 끊으므로
  출고리스트 `계산서금액`에 포함돼 있다(0188 건: 14,610,800원에 450,000원이 들어 있다).
  빼는 건 DN에 쓸 라인을 고를 때뿐. 이걸 안 빼면 `Unit Price` XLOOKUP이 SO에서 못 찾아
  단가 0원짜리 행이 DN에 남는다
  자동 입력은 **자기검증 통과분만** — 단일 날짜는 `Σ PO Total ICO == 계산서금액`.
  **같은 SO가 여러 날 나갔으면 PO 행의 ICO를 날짜별 계산서금액에 배정한다**
  (`split_by_amount`) — `PO_국내`는 분할출고마다 행을 따로 두므로 대개 정확히 나뉜다
  (2026-03~07 실측 12건 중 10건 유일 배정, 모호 0건).
  **안 나뉘는 이유를 구분해야 한다** (`_solve_split`의 사유):
  - `no_split`(나눌 방법이 아예 없음) + 합계가 PO ICO와 일치 → **출고는 한 번이고
    나머지는 단가 정정 행**이다. 첫 날 한 건으로 기록하고 뒤 행은 건너뛴다.
    2026-05 `SOD-2026-0306`: 5/11 계산서 9,956,592 → 5/13에 `L260441-1R`로 103,616인데,
    그 행은 `AMOUNT`가 10,060,208로 바뀐 **차액**이다 (출고는 5/11 8개 한 번뿐)
  - `ambiguous`(결과가 갈림) → 출고는 여러 번인데 어느 쪽인지 모른다. 한 건으로 뭉치면
    안 된다. 단가가 같은 라인이 날을 나눠 나가면 여기 온다
  - 계산서금액이 **음수**인 행이 섞이면(반품) 무조건 '확인 필요' — 출고/반품/재출고를
    어떻게 적을지는 사람이 정한다 (2026-03 `SOD-2026-0280`)

  **금액 위에 근거 두 가지를 얹는다** (`_narrow`):
  1. **JOB NO ↔ `PO_국내.NOAH O.C No.`** (회차 접미사 `-1R`을 떼고 비교) — 출고리스트에는
     `Line item`이 없고, 그 출고가 어느 PO 행인지 적힌 건 JOB NO뿐이다. 대개 주문 전체가
     O.C No. 하나라(986 SO 중 973) 라인을 못 가르지만, **라인마다 따로 있으면 그게 곧
     라인이다** (2026-09 `SOD-2026-0401`: NOS185 1대 2,560,000원 × 2라인이라 금액으로는
     두 가지인데 L260604 = L1 · L260605 = L2). 쓸 수 있으면 **늘** 걸어 금액과 교차검증하고,
     부딪치면 '확인 필요'. JOB NO가 하나라도 PO와 짝이 없으면(오기 — 3~9월 698행 중 9행)
     그 SO에는 안 쓴다 — 틀린 근거로 거르면 정답이 빠진다
  2. **이미 기록된 날짜의 DN** — 그래도 갈릴 때만. 풀린 건에 걸면 사람이 부속 라인까지 적어
     둔 기록 때문에 멀쩡한 배정이 떨어진다

  근거를 걸어 남는 해가 없으면 `no_split`이 아니라 `conflict`다 — `no_split`으로 두면
  단가 정정 경로로 새서 뒤 날짜가 조용히 건너뛰어진다. '확인필요'의 `내용`은 사유별로
  다르게 적는다(`SPLIT_FAILURE_DETAIL`) — "안 나뉩니다" 한 문구로는 사람이 뭐가 애매한지 몰랐다.
  JOB NO의 `-1R` 접미사 **유무**로는 단가 정정과 분할출고를 못 가른다 — 정상 분할출고에도 붙는다.
  **`세금계산서 발행일`은 채우지 않는다 — 사람이 직접 입력하는 칸이다** (2026-08-07 사용자
  지시). 발행 시점은 출고와 별개고(월합 거래처는 월말에 끊는다) 이 날짜의 '월'이 Order Book
  매출 인식월을 정한다 — 공란이면 미인식(Backlog 잔류)이라 잘못된 월에 매출이 잡히지 않는다.
  다만 **월합 거래처**는 Remarks를 물려줘 나중에 발행일을 채울 때 어느 날짜를 쓸지 알 수
  있게 한다. 문구의 출처는 **`Customer_국내.REMARK`(월합 키워드 매칭분)가 우선**이고 기존 DN
  최빈값은 폴백 — DN 이력에서 유도하면 거래처 약정이 바뀌었을 때 낡은 문구가 새 행마다
  복제된다 (2026-08-24 실측: 스칸텍 마스터는 '월 25일 마감, 말일자 세금계산서'인데 기존 DN의
  '25일 마감, 월합세금계산서'가 `DND-2026-0788~0790` 16행에 딸려왔다).
  멱등 판정은 `(SO_ID, 출고일)` **와** "라인·수량 조합이 **정확히 같은** 출고가 다른 날짜로
  이미 기록됨" 둘 다 본다 (사람이 실제 출고일을 알고 하루 이틀 다른 날로 적는 경우가 있다 —
  2026-03 `SOD-2026-0156`). 뒤쪽을 '라인별 누계 ≥ 필요수량'으로 보면 안 된다 — 분할출고에서
  **뒤 회차가 앞 회차 수량에 가려 통째로 사라진다** (2026-07 `SOD-2026-0713`: 7/23 L1 1개를
  8/6의 L1 2개가 덮었다).
  뒤쪽 판정은 **실행 전 시트 상태만** 봐야 한다 — 실행 중 추가분까지 보면 한 SO가 여러 날
  나갈 때 앞 출고 때문에 뒤 출고가 통째로 사라진다 (2026-05 `SOD-2026-0188`에서 실제로 났다).
  그리고 똑같이 생긴 기록이 **다른 회차의 것**일 수 있다 — 균등 분할출고(40 = 20 + 20)는
  뒤 회차가 앞 회차와 라인·수량까지 같다 (2026-09 `SOD-2026-0868`: 9/3 기록 때문에 9/11
  출고가 '이미 입력됨(다른 출고일)'로 빠졌다). 그래서 **`PO_국내` Status로 가른다**
  (`_billed_beyond_dn`) — 이번 기간까지 `Invoiced`된 수량 − DN 수량에 이 출고가 라인마다
  다 들어가면 아직 안 적힌 출고다. 이 대조는 실행 중 추가분까지 센다('있는가'가 아니라
  '몫이 남았는가'라서). **SO 잔량으로 가르면 안 된다** — SO엔 아직 안 나간 회차까지 들어 있어
  날짜만 다르게 적은 부분 출고가 '자리가 있다'로 보여 두 번 들어간다.
  출고리스트는 같은 주문·같은 날을 두 줄로 적기도 해서(`SOD-2026-0467`) 이벤트를
  `(SO_ID, 출고일)`로 합친 뒤 순회한다.
  **`(SO_ID, 출고일)`이 이미 있다고 그날 기록이 완결된 것은 아니다** — 출고리스트는 같은 날
  출고에 행이 **뒤늦게** 붙는다 (2026-10 `SOD-2026-0357`/`0902`: 10/26 본품 L1~L3을 기록한 뒤
  같은 날짜로 선급검사 비용 L4 행이 붙었고, 키만 보고 통째로 건너뛰어 '추가할 행이 없습니다'가
  났다). 그래서 기록된 날도 끝까지 계산해 **그날 DN에 라인째 없고 + 이번 기간 PO `Invoiced`에
  있고 + 공장 계산서가 DN보다 그만큼 앞선**(`_billed_beyond_dn`) 라인만 **새 DN_ID**로 넣는다
  (`_unrecorded_lines` — 9월 선급검사비용 DND-2026-0843~0845도 사람이 별도 DN으로 적었다;
  이미 나간 거래명세표를 바꾸지 않는다). 수량만 다른 라인·PO에 따로 없는 부속은 손대지 않고,
  계산하다 걸리면 확인 목록이 아니라 예전처럼 '이미 입력됨'이다 — 사람이 이미 적은 출고다.
  P03~P10 전 기간 리플레이에서 바뀐 것은 이 2라인뿐이었다
- **출고리스트 `SO_ID`는 칸이 하나라, 발주 하나가 SO 여러 개를 묶으면 앞 SO만 적힌다**
  (`dn_recorder._expand_shared_po`). 2026-10 `ND-0912`(SOD-2026-0908 L1 + 0909 L2, 같은
  고객 PO)가 이 모양이라 '금액 불일치'로 떴다. 그래서 `RCK ODER`(= `PO_ID` — 3~10월 741행
  전수 일치)로 그 발주의 이번 기간 계산서 행이 걸친 SO를 찾아 **SO별 출고로 펴고**, 금액
  자기검증은 **발주 단위**(Σ ICO == 계산서금액)로 건다. 펼친 SO들은 **DN_ID 하나**를 같이
  쓴다 — 한 번에 나간 한 묶음이고 사람도 그렇게 적어 왔다(DND-2026-0395/0749). 단
  사업자번호가 같을 때만 묶는다(한 DN에 두 거래처 = 거래명세표에 남의 품목).
  확신이 없으면 펴지 않는다 — 그 발주가 기간 중 여러 번 나오거나, 나눠 줄 SO가 출고리스트에
  따로 있거나, 다른 발주의 계산서가 섞인 SO가 있거나, 발주 합계도 안 맞으면 기존 경로로
  '확인필요'에 가고 `내용`에 그 사정이 붙는다
- **읽고 쓰는 CLI는 읽기 핸들을 넘기지 않는다** (`dn_recorder.load_source_frames`).
  `pd.ExcelFile`은 닫을 때까지 파일을 붙잡는다. 그걸 열어 둔 채 Excel에게 같은 파일을
  열라고 하면 **우리 프로세스가 우리를 막는다** — Excel이 `ReadOnly=True`로 열거나
  아예 열기에 실패한다. 2026-08-07 실사용에서 이 순서로 두 번 다 터졌다
  (`with pd.ExcelFile(...)` 한 줄이 없어서). `tests/test_dn_recorder.py`가 읽은 뒤
  파일을 rename해 보는 것으로 감시한다 (Windows는 열린 핸들이 있으면 rename을 막는다)
- **읽기 전용으로 열린 워크북은 조용히 저장에 실패한다** (`dn_writer.py`).
  `ReadOnly=True`에서도 **쓰기는 메모리에서 멀쩡히 되고 표 범위도 늘어나서**
  코드가 `A1:T1436`을 읽고 "4행 추가 완료"라고 보고하는데, `Save()`는 예외도 없이 무시되고
  파일은 그대로다 (`DisplayAlerts=False`면 '다른 이름으로 저장' 대화상자도 안 뜬다 —
  2026-08-07 실측·재현). 그래서 (1) `ReadOnly`를 확인해 **쓰기 전에** 막고,
  (2) 저장 뒤 파일의 mtime·size가 실제로 움직였는지 확인한다. 마스터 파일에 쓰는 경로는
  "COM이 예외를 안 냈다"를 성공으로 치면 안 된다
- **순서가 규약이다: 닫혀 있는지 확인 → 백업 → Excel 열기** (`dn_writer.append_lines`).
  **Excel이 워크북을 열면 읽기조차 막힌다**(실측: `open(path,'r+b')`도 `shutil.copy2`도
  PermissionError). 그래서 Excel을 띄운 뒤에는 백업 사본을 뜰 수 없다 — 되돌릴 곳 없이
  마스터를 건드리게 된다. 워크북이 이미 열려 있으면 붙어서 쓰지 않고 **닫고 오라고 한다**.
  누가 잡고 있는지는 COM을 띄우기 전에 `open(path, 'r+b')`로 판정한다
- **`NOAH_SO_PO_DN.xlsx`는 openpyxl로 저장하면 안 된다** (`dn_writer.py`).
  피벗 3개·파워쿼리 연결 14개·쿼리테이블이 들어 있고 openpyxl은 그것들을 읽지도 쓰지도
  못해서 한 번 저장하면 통째로 사라진다. `reconcile_*.py`가 openpyxl을 쓰는 건 전부
  **새 결과 파일**을 만들 때뿐이다. 표에 행을 더할 때는 **마지막 데이터 행을 타일 복사**한다 —
  `DN_국내`에서 Excel이 자동으로 채우는 계산 열은 6개뿐이고 `Item`(XLOOKUP)·`Unit Price`·
  `AX Project no`(배열 수식)는 수식이 있어도 `calculatedColumnFormula`가 없어 행을 늘려도
  비어 있다. 복사하면 상대참조(`B1432` → `B1433`)가 따라오므로 그 위에 값 열만 덮어쓴다
- 납기현황 요약 행은 **주문 × 요청납기 × 공장출고일** 단위다. 한 주문 안에서 두 날짜 중 하나라도
  다르면 행을 나눈다 — 대표값 하나로 접으면 나머지 납기 약속이 회신에서 사라진다.
  나뉜 행이 비고만으로 구분되지 않을 때만 `(품목: ...)`를 덧붙인다.
  행 순서는 **접수가 빠른 주문부터**(주문의 가장 이른 `PO receipt date` → Customer PO → SO_ID)이고
  출고 예정일 순은 **주문 안에서만** 쓴다 (`처리중`은 그 주문의 끝). 정렬키를 행이 아니라 주문에
  매겨야 나뉜 행이 붙어 있다 — 출고 예정일이 1순위일 때 나뉜 주문 10건 중 7건이 다른 주문 사이로
  흩어졌다 (2026-09-17). 본문 표·첨부 xlsx·콘솔 미리보기가 같은 순서다

## Self-Improvement Loop

- After ANY correction from the user: update `tasks/lessons.md` with the pattern
- Write rules for yourself that prevent the same mistake
- Review lessons at session start for relevant project

## Task Management

1. **Plan First**: Write plan to `tasks/todo.md` with checkable items
2. **Verify Plan**: Check in before starting implementation
3. **Track Progress**: Mark items complete as you go
4. **Explain Changes**: High-level summary at each step
5. **Document Results**: Add review section to `tasks/todo.md`
6. **Capture Lessons**: Update `tasks/lessons.md` after corrections
