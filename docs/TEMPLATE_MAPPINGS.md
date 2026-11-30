# Template Cell Mappings

각 문서 유형별 템플릿 셀 매핑 정보입니다.

---

## 거래명세표 (`templates/ts_template_local.xlsx`)

**생성기**: `ts_generator.py` (xlwings)
**데이터 소스**: DN_국내 (납품) / PMT_국내 (선수금)

### 고정 필드 (Header)

| 셀 | 필드명 | 설명 | 데이터 소스 |
|----|--------|------|-------------|
| B2 | DATE | 날짜 (`DATE : YYYY. MM. DD`) | 출고일 (dispatch_date) |
| B7 | 고객명 | `{고객명} 귀하` | customer_name |

### 동적 필드 (Item List)

아이템 시작 행은 동적 탐지 (`TS_HEADER_LABELS`로 `월/일`, `품명` 등 검색).

**열 너비는 템플릿이 아니라 `config.TS_COLUMN_WIDTHS`가 정한다** — 생성 시 매번 덮어쓴다.
F(단가)·H(세액)는 본문 기준으로는 과폭이지만 상단 공급자 박스(상호 F3, 종목 H5, 주소 F4:H4)가
같은 열을 쓰므로 줄이면 헤더가 잘린다. 근거 수치는 config의 `TSColumnWidths` 주석 참조.

| 열 | 필드명 | 설명 |
|----|--------|------|
| A | 월/일 | 출고일 (MM/DD) |
| B | 품명 | **고객 품번 + 품목명** — `"{SO_국내.Model code} {item_name}"`, 품번 없으면 품목명만 (`build_item_description`). Model code는 문자열로 읽는다(숫자로 읽으면 `.0`·앞 0 손실) |
| C | 비고 | 월합=행별 Customer PO > 선수금='선수금' > 행별 호선명·현장명(SO_국내.Remarks, 모든 거래처) > 빈 값 (`build_row_remark`) |
| D | 규격 | 고정값 "EA" |
| E | 수량 | item_qty |
| F | 단가 | unit_price |
| G | 공급가 | 수량 × 단가 |
| H | 세액 | 공급가 × 10% |

### 하단 영역 (동적 위치)

| 위치 | 필드명 | 설명 |
|------|--------|------|
| PO No 행 (B열) | PO No | Customer PO 번호. 모든 거래처: SO_국내.Remarks(호선명·현장명)를 발주번호별 괄호 병기 — `SCT2605-134 (한화-H4394, ...)`. 내부 메모는 SO_국내.Comment라 안 실린다 |
| 소계 행 | SUM | E/G/H열 합계 수식 |
| 합계 행 (G열) | 합계 | 공급가 + 세액 |

---

## PI — Proforma Invoice (`templates/proforma_invoice.xlsx`)

**생성기**: `pi_generator.py` (xlwings)
**데이터 소스**: SO_해외

### 고정 필드 (Header)

| 셀 | 필드명 | 설명 | 데이터 소스 |
|----|--------|------|-------------|
| A9 | Consigned to | 수취인 주소 (Customer address) | SO_해외 |
| A10 | Consigned country | 수취인 국가 | SO_해외 |
| C10 | Consigned TEL | 수취인 전화번호 | SO_해외 |
| E10 | Consigned FAX | 수취인 팩스번호 | SO_해외 |
| A12 | Vessel Name or Flight No | 선박명 또는 항공편 | — |
| B13 | From | 출발지 | 고정값 "INCHEON, KOREA" |
| B14 | Destination country | 도착 국가 | SO_해외 |
| D15 | Departs on or about | 출발 예정일 | — |
| G4 | Invoice No | SO_ID | SO_해외.SO_ID |
| G5 | L/C No | 신용장 번호 | SO_해외 |
| G15 | PO No (Customer) | 고객 PO 번호 | SO_해외.Customer PO |
| G17 | Incoterms | 인코텀즈 | SO_해외.Incoterms |
| I4 | Invoice date | 인보이스 발행일 | 오늘 날짜 |
| I5 | L/C date | 신용장 발행일 | SO_해외 |
| I11 | HS CODE | 관세 코드 | — |
| I15 | PO Date (Customer) | 고객 PO 일자 | SO_해외.PO receipt date |

### 동적 필드 (Item List - Row 18~)

| 열 | 필드명 | 설명 |
|----|--------|------|
| A | Item name | **모델 번호 + Item name** (`SO_해외.Model code`, 없으면 Item name만) |
| E | Quantity | 수량 |
| G | Unit Price | 단가 (sales_unit_price) |
| I | Amount | 금액 (수량 × 단가) |

**2페이지 지원**: 아이템이 많으면 Row 53부터 2페이지 헤더 사용.

---

## CI — Commercial Invoice (`templates/commercial_invoice.xlsx`)

**생성기**: `ci_generator.py` (xlwings)
**데이터 소스**: DN_해외 + Customer_해외 + SO_해외 (모델 번호·OS name 보강)

> PI와 동일한 셀 구조이나, 데이터 소스가 DN_해외이며 아래 차이점이 있습니다.

### 라인별 HS CODE (모든 CI·PL 공통)

HS CODE는 문서당 하나가 아니라 **라인마다** 찍는다 (2026-09-04 양식 통일).
**양식은 템플릿 파일이 소유한다** (2026-09-07) — 생성기는 값만 쓴다.
구 양식은 `templates/Old/`에 있다.

| 위치 | 구 양식 (`Old/`) | 지금 템플릿 |
|------|------------------|-------------|
| 품목명 병합 (헤더~Total 행) | `A:D` | **`A:C`** (D를 HS 열로 내줌) |
| `D18` | 품목명 병합 안 | **`HS CODE`** |
| `D20`~ | 품목명 병합 안 | **HS 코드 자리** (텍스트 서식 `@`, 가운데 정렬) |
| `H12`/`I12` | `HS CODE: ` / `8481.90.0000` | **공란** (문서 단위 HS가 라인별과 충돌) |
| C 열 폭 | 13.83 | D가 가져간 만큼 되돌림 (**품목명 폭 = 구 양식 A:D**) |
| D 열 폭 | 7.33 / 6.66 | 가장 긴 표기(`8481.90.0000`) 기준 — CI 14.5 / PL 14.33 |
| E~I 열 폭 | — | **구 양식 그대로** |
| 인쇄 배율 | 없음 | **`FitToPagesWide = 1`** (초과분 흡수, 실측 89%) |

생성기는 값을 쓰기 전에 `excel_helpers.assert_hs_template()`으로 **구 양식 혼입을 막는다**
— 구 양식이면 D에 쓴 코드가 병합 셀에 삼켜져 조용히 사라진다.
`tests/test_doc_layout.py: TestHsTemplateShape`가 템플릿 실물을 감시한다.

값은 `hs_code.enrich_hs_codes()`가 붙인 `_hs_code` **열**에서 온다 — 생성기가 Model
number로 재정렬하므로 열로 붙여야 코드가 행을 따라간다.

- 거래처 고유 코드를 받지 않은 문서 → `config.DEFAULT_HS_CODE`(`8481.90.0000`)를 일괄
- `config.HS_LINE_CUSTOMERS`(SECTORIEL) → 기본값 대신 **고객 코드로 한 장만**
  (파일명도 `CI_*`/`PL_*` 그대로). 양식은 같고 D열 값만 고객 코드다.
  예전의 수출신고용 + 고객 제출용(`CI-HS_*`/`PL-HS_*`) 두 장은 2026-11-06에 없앴다.
  `OS name`이 없으면(SO 조인 실패) 기본값으로 메우지 않고 문서를 만들지 않는다
- 어느 쪽이든 **운임 줄은 빈칸** (물품이 아니라 HS가 없다)

### PI와의 차이점

| 항목 | PI | CI |
|------|----|----|
| 데이터 소스 | SO_해외 | DN_해외 |
| G4 번호 (PI: Invoice No / CI: CI No) | SO_ID | DN_ID |
| Invoice Date (I4) | 오늘 날짜 | dispatch_date (없으면 today) |
| ITEM_START_ROW | 18 | **20** (Row 19 = Electric Actuator 카테고리 라벨) |
| G5 | L/C No | **Incoterms** |
| I5 | L/C Date | **Payment Terms** |
| H열 (아이템 행) | — | 각 행에 currency 표시 |
| A열 품목명 | Item name | **모델 번호 + Item name** |
| 아이템 정렬 | — | 모델 번호 오름차순 |
| Total E열 | — | SUM(Qty) |
| Total F열 | — | "EA" |

### 고정 필드 (Header)

| 셀 | 필드명 | 설명 | 데이터 소스 |
|----|--------|------|-------------|
| A9 | Bill to 1 | 청구처 주소 1행 | Customer_해외.Bill to 1 |
| A10 | Bill to 2 | 청구처 주소 2행 | Customer_해외.Bill to 2 |
| A11 | Bill to 3 | 청구처 주소 3행 | Customer_해외.Bill to 3 |
| B14 | From | 출발지 | 고정값 "INCHEON, KOREA" |
| B15 | Destination | 도착 국가 | bill_to_3 (국가명) |
| G4 | CI No | DN_ID (라벨 F4 `CI No:` — 2026-11-16 사용자가 템플릿에서 `Invoice No:`를 바꿨다. PL도 같은 라벨) | DN_해외.DN_ID |
| G5 | Incoterms | 인코텀즈 | SO_해외.Incoterms (DN→SO JOIN) |
| G16 | PO No (Customer) | 고객 PO 번호 | DN_해외.Customer PO |
| I4 | Invoice date | **출고일** (없으면 오늘) — FI(선적일)와 다른 건 의도 (2026-11-06 사용자 결정) | DN_해외.출고일 (`dispatch_date`) |
| I5 | Payment Terms | 결제 조건 | Customer_해외.Payment terms |
| I12 | HS CODE | **비움** (라인별 D열로 이동) | — |
| I16 | PO Date (Customer) | 고객 PO 일자 | DN_해외.PO receipt date |

### Shipping Mark 영역

| 셀 | 필드명 | 데이터 소스 |
|----|--------|-------------|
| A32 | Customer Name | Customer_해외.customer_name |
| A33 | Bill to 3 | Customer_해외.Bill to 3 |
| C34 | PO No | DN_해외.Customer PO |

### 동적 필드 (Item List - Row 20~)

| 열 | 필드명 | 설명 |
|----|--------|------|
| A | Item name | **모델 번호 + Item name** (SO_해외에서 보강) |
| E | Quantity | 수량 |
| G | Unit Price | 단가 (unit_price → sales_unit_price fallback) |
| **H** | **Currency** | 통화 (각 행에 표시) |
| I | Amount | 금액 (수량 × 단가) |

### Total 행

| 열 | 내용 |
|----|------|
| E | SUM(Qty) |
| F | "EA" |
| H | Currency |
| I | SUM(Amount) |

### SO 라인 보강 로직 (모델 번호 / OS name)
- `DocumentService._enrich_from_so_lines()` — SO_해외에서 **SO_ID + Line item 복합키**로 모델 번호·OS name 조회
- 모델 번호 열은 `SO_해외.Model code` — 2026-11-17에 `Model number`에서 이름이 바뀌었다. 읽는 곳(보강·정렬·앞붙임·COO·HS)은
  전부 `'model'` 별칭으로 찾는다 — 열 이름을 박아 두면 이름이 바뀔 때 그곳만 조용히 빠진다(11/20~11/30 OC 실측,
  `tests/test_model_code.py`가 생성기 소스를 감시). `AX Project number`는 모델 번호 자리에 쓰지 않는다
- DN에 여러 SO_ID가 섞여 있어도 모든 아이템을 매칭
- 품목명: `"{모델 번호} {Item name}"` (모델 번호 없으면 Item name만)
- 아이템을 모델 번호 오름차순으로 정렬 (`utils.sort_by_model` — CI·PL 공통)

### Weight 보강 로직 (PL 전용)
- `DocumentService._enrich_with_weight()` — PO_해외의 Model + 옵션을 Weight 시트와 매칭하여 Net Weight(단위중량) 자동 조회
- DN 아이템을 **(SO_ID, Line item) 복합키**로 PO_해외와 조인 → PO 라인의 `Model`(AN열) + 옵션(AO~BH열, Y표시) 획득
- 매핑 규칙 (`build_po_line_weight_map()` / `resolve_weight_code()`):
  - PO Model에서 `NA`/`SA` 접두어 제거 → Weight 시트 `MODEL` base 코드
  - 무게 영향 옵션(`config.WEIGHT_OPTION_SUFFIX`: INTEGRAL/IMS/LCU/PCU+PIU/SCP/EXP)을 접미사로 부착해 `MODEL` 코드 조회
  - 복수 옵션 시 `config.WEIGHT_OPTION_PRIORITY` 최상위 1개 사용 (단, LCU+PCU 동시는 결합코드 `…LP` 우선)
  - 옵션 조합 행 없으면 base Model 무게로 폴백, base도 없으면 공란
- 매칭 결과를 `'Weight per unit'` 컬럼으로 items_df에 추가 → pl_generator가 G열에 자동 출력
- Weight/PO 시트가 없거나 매칭 실패 시 graceful fallback (빈 값)


---

## PL — Packing List (`templates/packing_list.xlsx`)

**생성기**: `pl_generator.py` (xlwings)
**데이터 소스**: DN_해외 + Customer_해외 + SO_해외 (모델 번호·OS name 보강) + Weight 시트

> CI와 동일한 헤더 구조이나, 아이템 열이 다릅니다 (단가/금액 대신 Weight/CBM).
> 라인별 HS CODE도 CI와 **같은 규칙**으로 만들어진다 — 위 CI 절의 표 참조.
> (두 문서는 늘 같이 첨부되므로 규칙이 갈리면 안 된다.)

### 고정 필드 (Header)

| 셀 | 필드명 | 설명 | 데이터 소스 |
|----|--------|------|-------------|
| A9 | Bill to 1 | 청구처 주소 1행 | Customer_해외.Bill to 1 |
| A10 | Bill to 2 | 청구처 주소 2행 | Customer_해외.Bill to 2 |
| A11 | Bill to 3 | 청구처 주소 3행 | Customer_해외.Bill to 3 |
| G4 | CI No | DN_ID — CI와 같은 번호 (라벨 F4 `CI No:` — 2026-11-16 사용자가 템플릿에서 `Invoice No:`를 바꿨다) | DN_해외.DN_ID |
| G5 | Incoterms | 인코텀즈 | SO_해외.Incoterms (DN→SO JOIN) |
| I4 | Invoice date | **출고일** (없으면 오늘) — FI(선적일)와 다른 건 의도 (2026-11-06 사용자 결정) | DN_해외.출고일 (`dispatch_date`) |
| I12 | HS CODE | **비움** (라인별 D열로 이동) | — |
| G16 | PO No (Customer) | 고객 PO 번호 | DN_해외.Customer PO |
| I16 | PO Date (Customer) | 고객 PO 일자 | DN_해외.PO receipt date |
| B14 | From | 출발지 | 고정값 "INCHEON, KOREA" |
| B15 | Destination | 도착 국가 | bill_to_3 (국가명) |

### Shipping Mark 영역

| 셀 | 필드명 | 데이터 소스 |
|----|--------|-------------|
| A34 | Customer Name | Customer_해외.customer_name |
| A35 | Bill to 3 | Customer_해외.Bill to 3 |
| C36 | PO No | DN_해외.Customer PO |

### 동적 필드 (Item List - Row 20~)

| 열 | 필드명 | 설명 |
|----|--------|------|
| A | Item name | **모델 번호 + Item name** (CI와 동일 보강 로직) |
| E | Customer PO | 고객 PO No. |
| F | Quantity | 수량 |
| G | Net Weight | KG/PC — **PO_해외 Model+옵션 → Weight 시트 자동 조회** |
| H | Gross Weight | Kg (gross_weight) |
| I | CBM | Measurement (cbm) |

### Total 행

| 열 | 내용 |
|----|------|
| F | SUM(Qty) |
| G | SUMPRODUCT(Qty, 단위중량) — 총 Net Weight |
| H | SUM(Gross Weight) |
| I | SUM(CBM) |

---

## Final Invoice (`templates/final_invoice.xlsx`)

**생성기**: `fi_generator.py` (xlwings) — 출력은 xlsx + PDF (COO와 같은 규약: PDF 변환 실패는 xlsx를 남기고 실패로 집계)
**데이터 소스**: DN_해외 + SO_해외 + Customer_해외 (3-way JOIN)

### 고정 필드 (Header)

| 셀 | 필드명 | 설명 | 데이터 소스 |
|----|--------|------|-------------|
| C7 | Customer PO | 고객 PO 번호 (C7:E7 병합) — 실린 라인의 것 전부, 여럿이면 `, `로 잇고 경고 | SO_해외.Customer PO |
| H7 | Invoice No | 인보이스 번호 = **INV 번호** (H7:I7 병합). INV가 빈 라인은 예전처럼 DN_ID | DN_해외.INV_ID (`COLUMN_ALIASES['invoice_no']`) — `fi_invoice.build_fi_references()` |
| C8 | PO Date | 고객 PO 일자 (C8:E8 병합) — Customer PO와 같은 순서로 하나씩 (빈 것은 `-`) | SO_해외.PO receipt date |
| A9 | (라벨) | `Delivery Note No.:` (A9:B9 병합) — **템플릿 고정 텍스트**. 생성기가 값 쓰기 전에 확인한다 | - |
| C9 | Delivery Note No. | 실린 라인의 DN 번호 전부 (C9:E9 병합) — CI·PL·COO는 이 번호로 나간다 | DN_해외.DN_ID |

C7~C9는 값이 길면(한 인보이스에 PO·DN 여럿) `layout_merged_lines()`가 줄을 바꾸고 행을 키운다 — 병합 칸은 넘친
글자를 잘라낸다. 한 줄에 들어가면 행 높이는 그대로다.
| H8 | Invoice Date | 인보이스 발행일 = 선적일 (H8:I8 병합) | DN_해외.선적일 (`ship_date` — `resolve_invoice_date()`: 라인마다 다르면 가장 늦은 날, 공란이면 오늘 + 경고). **`dispatch_date`가 아니다** — 그 별칭은 `출고일`로 풀린다 |
| H9 | Payment Terms | 결제 조건 (H9:I9 병합) | Customer_해외.Payment terms |
| H10 | Delivery Terms | 인코텀즈 (H10:I10 병합) | SO_해외.Incoterms (DN merge 시 SO 우선) |
| A12 | Customer Address 1 | 청구처 주소 1행 | Customer_해외.Bill to 1 |
| A13 | Customer Address 2 | 청구처 주소 2행 | Customer_해외.Bill to 2 |
| A14 | Customer Address 3 | 청구처 주소 3행 | Customer_해외.Bill to 3 |
| G12 | Delivery Address | 배송 주소 | DN_해외.Delivery Address |

### 인보이스 단위 = INV 번호

`DN_해외`의 INV 컬럼에 같은 번호를 넣은 행 전부가 인보이스 한 장입니다 (`fi_invoice.py`). `create_fi.py`에
INV 번호·DN_ID·발주번호(`--po`) 어느 것을 넣어도 같은 번호는 같은 문서가 나옵니다.
- 파일명: `FI_{INV 번호}_{RCK_PO}[_{Customer_PO}]_{고객명}_{날짜}.xlsx` (RCK PO가 여럿이면 `+`, Customer PO는 하나일 때만)
- 한 DN에 INV가 일부 라인에만 있거나, 한 INV에 거래처·통화가 둘이면 만들지 않습니다
- INV가 빈 DN은 아래 예전 방식 그대로입니다 (Invoice No = DN_ID)

### 발주번호(RCK PO) 자동 분리 — INV 번호가 없는 DN

DN_ID 내에 복수 RCK PO가 포함된 경우, `create_fi.py`가 자동 감지하여 발주번호별로 별도 FI를 생성합니다
(전부 같은 Invoice No로 나가므로 경고를 띄웁니다).
- 단일 RCK PO → 1개 FI (`FI_{DN_ID}_{RCK_PO}_{고객명}_{날짜}.xlsx`)
- 복수 RCK PO → PO별 FI 생성 (`FI_{DN_ID}_{RCK_PO}_{Customer_PO}_{고객명}_{날짜}.xlsx`)
- 발주번호 기준(`--po`) → 복수 DN 통합 1개 FI (`FI_{Customer_PO}_{RCK_PO}_{고객명}_{날짜}.xlsx` — RCK PO가 여럿이면 `+`로 연결)
- 파일명의 RCK PO는 `DN_해외.RCK PO` 값(`NO-XXXX`)이다. 컬럼이 없거나 공란이면 생략
- 각 FI의 Customer PO (C7), PO Date (C8) 등 헤더는 해당 PO 그룹의 데이터로 채워짐

### 동적 필드 (Item List - Row 17~)

헤더 행은 Row 16, 데이터는 Row 17부터.

| 열 | 필드명 | 설명 |
|----|--------|------|
| A (A:D 병합) | Item name | 품목명 |
| E | Quantity | 수량 |
| F | Unit Price | 단가 |
| G | Currency | 통화 (신규) |
| I | Amount | 금액 (수량 × 단가) |

### Total 행

| 열 | 내용 |
|----|------|
| E | SUM(Qty) |
| F | "EA" |
| G | Currency |
| I | SUM(Amount) |

---

## Order Confirmation (`templates/order_confirmation.xlsx`)

**생성기**: `oc_generator.py` (xlwings)
**데이터 소스**: SO_해외 + Customer_해외 (2-way JOIN)

> FI와 동일한 레이아웃에 H11(Shipping method), H열(Dispatch date)이 추가된 형태. SO_ID 기반.

### 고정 필드 (Header)

| 셀 | 필드명 | 설명 | 데이터 소스 |
|----|--------|------|-------------|
| C7 | Customer PO | 고객 PO 번호 (C7:E7 병합) | SO_해외.Customer PO |
| H7 | Invoice No | SO_ID (H7:I7 병합) | SO_해외.SO_ID |
| C8 | PO Date | 고객 PO 일자 (C8:E8 병합) | SO_해외.PO receipt date |
| H8 | Invoice Date | OC 발행일 (H8:I8 병합) | 오늘 날짜 |
| H9 | Payment Terms | 결제 조건 (H9:I9 병합) | Customer_해외.Payment terms |
| H10 | Delivery Terms | 인코텀즈 (H10:I10 병합) | SO_해외.Incoterms |
| H11 | Shipping method | 배송 방법 (H11:I11 병합) | SO_해외.Shipping method |
| A12 | Customer Address: | 라벨 (고정) | — |
| A13 | Customer Address 1 | 청구처 주소 1행 | Customer_해외.Bill to 1 |
| A14 | Customer Address 2 | 청구처 주소 2행 | Customer_해외.Bill to 2 |
| A15 | Customer Address 3 | 청구처 주소 3행 | Customer_해외.Bill to 3 |
| G12 | Delivery Address: | 라벨 (고정) | — |
| G13 | Delivery Address | 배송 주소 | SO_해외.납품 주소 |

### 동적 필드 (Item List - Row 18~)

헤더 행은 Row 17, 데이터는 Row 18부터.

| 열 | 필드명 | 설명 |
|----|--------|------|
| A (A:D 병합) | Description | **모델 번호 + Item name** (`SO_해외.Model code`, 없으면 Item name만 — `build_item_description`. 메뉴 5번 화면도 같은 줄을 찍는다) |
| E | Qty | 수량 |
| F | Unit Price | 단가 |
| G | Currency | 통화 |
| **H** | **Dispatch date** | **SO_해외.EXW NOAH** (OC 전용) |
| I | Amount | 금액 (수량 × 단가) |

### Total 행

| 열 | 내용 |
|----|------|
| E | SUM(Qty) |
| F | "EA" |
| G | Currency |
| I | SUM(Amount) |

---

## COO — Certificate of Origin (`templates/certificate_of_origin.xlsx`)

**생성기**: `coo_generator.py` (xlwings) → `DocumentService.generate_coo` → **xlsx + PDF**
**데이터 소스**: DN_해외 + SO_해외 + Customer_해외 (CI와 같은 `load_dn_export_data`, `Customer country` 추가)

> **수출자(RCK) 원산지 선언서**다 — 선언·서명은 RCK(CI의 Seller), 생산 공장 NOAH는 Manufacturer로 밝힌다
> (2026-10-14 — 샘플: Bifold 'Certificate of Country of Origin'). 근거는 NOAH가 RCK에 내주는 원산지확인서.
> 회사 정보(Exporter·Manufacturer)·선언문·서명 이미지는 **템플릿 고정**이다. CI·PL과 달리 **품목 행에 병합이
> 없다** — 행 높이는 자동 맞춤. 왜 이런 양식인지(상의 COO 대체 제안)는 `docs/원산지증명서_가이드.md`.

### 고정 필드 (Header) — 값 칸은 C:F 병합의 좌상단

| 셀 | 필드명 | 데이터 소스 |
|----|--------|-------------|
| C7 | Certificate No. | `COO-{DN_ID}` |
| C8 | Date of Issue | 출고일 (없으면 오늘) — CI Invoice Date와 같은 규칙 |
| C10:C14 | Exporter / Manufacturer | 템플릿 고정 (RCK 3줄 / NOAH 2줄) |
| C15:C17 | Consignee | Customer_해외.Bill to 1~3 (빈 줄 건너뜀, 다 비면 고객명) |
| C19 | Commercial Invoice No. | DN_ID (CI의 CI No.와 같다) |
| C20 | Order No. | 표에 실린 SO_ID (중복 없이, 콤마) |
| C21 | Customer Order No. | 표에 실린 Customer PO (중복 없이, 콤마) |
| C22 | Means of Transport | `{Shipping Method}, from INCHEON, KOREA` (여럿이면 ` / `) |
| C23 | Country of Destination | Customer_해외.Country (`Customer country`), 없으면 Bill to 3 |
| C24 | Country of Origin | 템플릿 고정 `REPUBLIC OF KOREA` |

긴 값은 `layout_address_rows`가 줄바꿈 + 행 높이를 확보한다 (병합 칸은 경계에서 잘린다).

### 동적 필드 (Item List - Row 27~)

헤더 행은 Row 26 (회색 바탕, **인쇄 시 페이지마다 반복**). 생성기가 `assert_coo_template`로 이 행과
Total 위치(D28)를 먼저 확인한다.

| 열 | 필드명 | 설명 |
|----|--------|------|
| A | No. | 1부터 순번 (정렬이 끝난 뒤 매긴다) |
| B | Customer PO | 업체 발주번호 — CI의 PO No.와 같다. SO 라인 번호는 고객 PO 라인과 달라 찍지 않는다 (`DNO-2026-0020`: 한 PO를 SO 5개로 받아 'Line 1'이 다섯 번 나왔다) |
| C | Item No. | 모델 번호 (`SO_해외.Model code` — 텍스트 서식, 앞 0 보존) |
| D | Model No. / Description | Item (품목명) |
| E | HS Code | 일반 = `DEFAULT_HS_CODE` / SECTORIEL = 고객 코드 사다리 (`hs_code.py`) |
| F | Qty | 수량 (못 읽으면 생성을 멈춘다 — 추정 수량을 찍지 않는다) |

- **운임 줄(`FEDEX COST` 등)은 싣지 않는다** — `hs_code.is_non_goods()`. 원산지를 증명할 물건이 아니다
- 정렬: Customer PO → SO_ID → SO Line item (숫자 순) — 헤더 Order No.도 이 순서

### Total · 맺음 블록

| 행 (템플릿) | 내용 |
|-------------|------|
| 28 | `Total` (D) + `=SUM(F)` |
| 29 | `*** END OF LIST ***` — 뒤에 품목을 덧붙이지 못하게 |
| 31~32 | STATEMENT + 선언문 (샘플 문구 그대로 — 회사명만 NOAH. 보관 기간을 약속하지 않는다) |
| 34~40 | For and on behalf of Rotork Controls Korea · Place of Issue(Seongnam) · RCK 서명 이미지(`sign_rotork.png`, A36) |

**맺음 블록(Total~Title)은 한 장에 모은다** — 자동 나누기가 그 안에 걸리면 마지막 품목 행 앞에 수동
나누기를 넣는다 (`_keep_closing_block`). 그래서 템플릿 인쇄는 **폭만 1장, 높이 자동**이다 — 높이까지
장수로 고정하면 Excel이 수동 나누기를 무시하고, 고정 배율(100%)은 프린터마다 열이 다음 장으로 밀린다.
페이지 나누기를 읽는 Excel은 **빈 Book1 없이** 띄운다 (`xlwings_app_context(add_book=False)`) — Book1이
있는 인스턴스는 쪽을 다르게 나눈다(실측). 한 장에 품목 약 8줄 (해외 DN 84%가 8줄 이하).

---

## 구현 상태

| 문서 유형 | 상태 | 생성기 | 템플릿 |
|-----------|------|--------|--------|
| PO (Purchase Order) | ✅ 완료 | `excel_generator.py` (openpyxl) | `purchase_order.xlsx` |
| TS (거래명세표) | ✅ 완료 | `ts_generator.py` (xlwings) | `ts_template_local.xlsx` |
| PI (Proforma Invoice) | ✅ 완료 | `pi_generator.py` (xlwings) | `proforma_invoice.xlsx` |
| CI (Commercial Invoice) | ✅ 완료 | `ci_generator.py` (xlwings) | `commercial_invoice.xlsx` |
| FI (Final Invoice) | ✅ 완료 | `fi_generator.py` (xlwings) | `final_invoice.xlsx` |
| OC (Order Confirmation) | ✅ 완료 | `oc_generator.py` (xlwings) | `order_confirmation.xlsx` |
| PL (Packing List) | ✅ 완료 | `pl_generator.py` (xlwings) | `packing_list.xlsx` |
| COO (Certificate of Origin) | ✅ 완료 | `coo_generator.py` (xlwings) + PDF | `certificate_of_origin.xlsx` |

---

## 구현 시 참고사항

1. **라이브러리**: PO는 openpyxl, 나머지(TS/PI/CI/FI/OC/PL)는 xlwings 사용
2. **동적 행 처리**: xlwings `Range.insert/delete` 패턴 (각 generator 참고)
3. **데이터 조회**: `get_value(data, 'internal_key')` 표준 API 사용 (`COLUMN_ALIASES` 매핑)
4. **데이터 소스**: 국내는 PO/DN/PMT_국내, 해외는 SO/DN_해외 + Customer_해외
5. **Excel COM 최적화**: `excel_helpers.py`의 `batch_write_rows()`, `xlwings_app_context()` 활용
