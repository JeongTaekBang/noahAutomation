"""
유틸리티 함수
=============

데이터 로드, 값 추출 등 공통 유틸리티 함수를 제공합니다.
"""

from __future__ import annotations

import logging
import re
from typing import Any, Callable

import pandas as pd

from po_generator.config import (
    NOAH_SO_PO_DN_FILE,
    NOAH_PO_LISTS_FILE,
    SO_DOMESTIC_SHEET,
    PO_DOMESTIC_SHEET,
    DN_DOMESTIC_SHEET,
    PMT_DOMESTIC_SHEET,
    SO_EXPORT_SHEET,
    PO_EXPORT_SHEET,
    DN_EXPORT_SHEET,
    CUSTOMER_DOMESTIC_SHEET,
    CUSTOMER_EXPORT_SHEET,
    WEIGHT_SHEET,
    COLUMN_ALIASES,
    META_COLUMNS,
    SPEC_START_COLUMN,
    OPTION_START_COLUMN,
    SPEC_FIELDS,
    OPTION_FIELDS,
    WEIGHT_OPTION_SUFFIX,
    WEIGHT_OPTION_PRIORITY,
)

logger = logging.getLogger(__name__)

# Excel 수식 인젝션 방지용 문자
FORMULA_ESCAPE_CHARS: tuple[str, ...] = ('=', '+', '-', '@')


def escape_excel_formula(value: Any) -> Any:
    """Excel 수식 인젝션 방지

    사용자 입력이 =, +, -, @로 시작하면 Excel에서 수식으로 해석될 수 있음.
    이를 방지하기 위해 앞에 작은따옴표(')를 추가.

    Args:
        value: 원본 값

    Returns:
        이스케이프된 값 (문자열인 경우만 처리)
    """
    # 선행 탭/개행/공백 뒤에 오는 수식 문자도 잡기 위해 제어문자를 제거 후 첫 문자 검사
    if isinstance(value, str):
        stripped = value.lstrip('\t\r\n ')
        if stripped and stripped[0] in FORMULA_ESCAPE_CHARS:
            # 표시 텍스트 보존을 위해 원본 값 앞에 따옴표만 추가
            return "'" + value
    return value


def to_text(value: Any) -> str:
    """숫자를 문자열로 변환 (앞 0 보존, 뒤 .0 제거)

    Excel에서 숫자로 읽힌 값을 원래 텍스트 형태로 복원합니다.
    예: 12345.0 -> '12345', '0123' -> '0123'

    각 generator(pi/ci/fi/oc/pl)에 중복 정의돼 있던 헬퍼를 공용으로 승격.
    """
    if pd.isna(value) or value == '':
        return ''

    # 이미 문자열이면 그대로 반환
    if isinstance(value, str):
        return value

    # float인 경우 .0 제거 (정수로 변환 가능하면 정수로)
    if isinstance(value, float):
        if value == int(value):
            return str(int(value))
        return str(value)

    return str(value)


def _get_safe_value(
    order_data: pd.Series,
    key: str,
    default: Any = ''
) -> Any:
    """안전하게 값 가져오기 (NaN 처리) - 내부용

    외부에서는 get_value()를 사용하세요. 별칭 매핑이 자동으로 적용됩니다.

    Args:
        order_data: 주문 데이터 Series
        key: 가져올 컬럼 키 (실제 컬럼명)
        default: 기본값 (값이 없거나 NaN인 경우)

    Returns:
        해당 키의 값 또는 기본값
    """
    value = order_data.get(key, default)

    # None 또는 pandas NaN/NA 체크
    if value is None or pd.isna(value):
        return default

    # 문자열 'nan' 체크 (대소문자 무관) - pandas가 가끔 이런 문자열을 반환
    if isinstance(value, str) and value.strip().lower() == 'nan':
        return default

    return value


# 하위 호환성을 위한 별칭 - Deprecated, get_value() 사용 권장
get_safe_value = _get_safe_value


_RESOLVE_SENTINEL = object()
# 캐시 키는 컬럼 라벨 내용(tuple) 기반.
# id(columns)는 GC 후 주소 재사용 시 다른 스키마의 매핑을 반환할 수 있어 사용하지 않는다.
_resolve_cache: dict[tuple[tuple, str], str | None] = {}


def resolve_column(
    columns: pd.Index | list[str],
    key: str,
) -> str | None:
    """별칭에서 실제 컬럼명 찾기

    Args:
        columns: DataFrame의 컬럼 목록 (df.columns)
        key: 내부 키 (예: 'customer_name') 또는 실제 컬럼명

    Returns:
        실제 컬럼명 또는 None (찾지 못한 경우)
    """
    cache_key = (tuple(columns), key)
    cached = _resolve_cache.get(cache_key, _RESOLVE_SENTINEL)
    if cached is not _RESOLVE_SENTINEL:
        return cached

    # 1. key가 이미 실제 컬럼명인 경우
    if key in columns:
        _resolve_cache[cache_key] = key
        return key

    # 2. key가 내부 키인 경우, 별칭에서 찾기
    aliases = COLUMN_ALIASES.get(key)
    if aliases:
        for alias in aliases:
            if alias in columns:
                _resolve_cache[cache_key] = alias
                return alias

    # 3. 대소문자 무시 검색 (fallback)
    key_lower = key.lower()
    for col in columns:
        if isinstance(col, str) and col.lower() == key_lower:
            _resolve_cache[cache_key] = col
            return col

    _resolve_cache[cache_key] = None
    return None


def get_value(
    order_data: pd.Series,
    key: str,
    default: Any = '',
) -> Any:
    """내부 키로 값 가져오기 (별칭 지원) - 표준 API

    COLUMN_ALIASES에 정의된 내부 키 또는 실제 컬럼명을 사용할 수 있습니다.
    외부에서 데이터에 접근할 때는 이 함수를 사용하세요.

    Args:
        order_data: 주문 데이터 Series
        key: 내부 키 (예: 'customer_name') 또는 실제 컬럼명
        default: 기본값 (값이 없거나 NaN인 경우)

    Returns:
        해당 키의 값 또는 기본값
    """
    # 실제 컬럼명 찾기
    actual_col = resolve_column(order_data.index, key)

    if actual_col is None:
        return default

    return _get_safe_value(order_data, actual_col, default)


def sort_by_model(items_df: pd.DataFrame) -> pd.DataFrame:
    """아이템을 모델 번호 오름차순으로 — CI·PL 공통 (같이 첨부되는 두 서류의 줄 순서가 같게)

    모델 번호 열은 품목명 앞붙임과 같은 `'model'` 별칭으로 찾는다 — 생성기마다 열 이름을
    따로 적어 두었더니 SO_해외가 `Model number` → `Model code`로 바뀐 날(2026-11-17)
    정렬만 조용히 빠졌다. 모델 번호가 없는 줄(운임 등)은 맨 뒤, 열이 없으면 원래 순서.
    """
    model_col = resolve_column(items_df.columns, 'model')
    if not model_col:
        return items_df
    return items_df.sort_values(by=model_col, ascending=True, na_position='last').reset_index(drop=True)


def _load_and_merge_sheets(
    xl: pd.ExcelFile,
    so_sheet: str,
    po_sheet: str,
    sheet_type: str,
) -> pd.DataFrame:
    """SO와 PO 시트를 로드하고 SO_ID로 병합

    Args:
        xl: ExcelFile 객체
        so_sheet: SO 시트명
        po_sheet: PO 시트명
        sheet_type: 시트 구분 ('국내' 또는 '해외')

    Returns:
        병합된 DataFrame (PO 기준, SO 정보 포함)
    """
    # SO 시트 로드 (고객 정보)
    df_so = pd.read_excel(xl, sheet_name=so_sheet)

    # PO 시트 로드 (발주 정보 + 사양)
    df_po = pd.read_excel(xl, sheet_name=po_sheet)

    # SO에서 필요한 컬럼만 선택 (PO에 없는 것들)
    # PO_ID가 없는 행(빈 행) 제외
    df_po = df_po[df_po['PO_ID'].notna()].copy()

    # SO_ID + Line item 복합키로 병합 (라인별 납기일 등 개별 데이터 보존)
    so_cols_to_merge = ['SO_ID', 'Line item', 'Customer PO', 'Customer name', 'Incoterms',
                        'Opportunity', 'Sector', 'Industry code',
                        'Sales Unit Price', 'Sales amount', 'Currency',
                        'PO receipt date', 'Requested delivery date', '납품 주소',
                        'Model number', 'Item name']
    # SO에 실제 존재하는 컬럼만 선택
    so_cols_to_merge = [c for c in so_cols_to_merge if c in df_so.columns]

    df_so_subset = df_so[so_cols_to_merge].copy()

    # Line item 컬럼 존재 시 SO_ID + Line item 복합키로 join
    join_keys = ['SO_ID']
    if 'Line item' in df_so_subset.columns and 'Line item' in df_po.columns:
        join_keys = ['SO_ID', 'Line item']
    else:
        # Line item 없으면 기존 방식 (SO_ID별 첫 행)
        df_so_subset = df_so_subset.drop_duplicates(subset='SO_ID', keep='first')

    # 참조측(SO) 중복 제거 — 손수 관리 Excel에 중복 (SO_ID, Line item)이 있으면
    # left merge가 PO 라인을 fan-out시켜 수량/금액이 이중 집계됨. 첫 행만 사용하고 경고.
    _dup = int(df_so_subset.duplicated(subset=join_keys).sum())
    if _dup:
        logger.warning(
            "%s: 중복 %s건 발견 (%s) — 첫 행만 사용 (fan-out 방지)",
            so_sheet, _dup, '+'.join(join_keys),
        )
        df_so_subset = df_so_subset.drop_duplicates(subset=join_keys, keep='first')

    # PO 기준으로 left join
    df_merged = df_po.merge(df_so_subset, on=join_keys, how='left', suffixes=('', '_SO'))

    # 시트 구분 추가
    df_merged['_시트구분'] = sheet_type

    return df_merged


def load_noah_po_lists() -> pd.DataFrame:
    """NOAH_SO_PO_DN.xlsx에서 데이터 로드

    국내/해외의 SO+PO 시트를 병합하여 하나의 DataFrame으로 합칩니다.
    새 파일이 없으면 기존 NOAH_PO_Lists.xlsx에서 로드합니다.

    Returns:
        합쳐진 주문 데이터 DataFrame

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
    """
    # 새 파일 우선 사용
    if NOAH_SO_PO_DN_FILE.exists():
        logger.info(f"데이터 로드: {NOAH_SO_PO_DN_FILE.name}")
        with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
            # 국내 데이터 로드 및 병합
            df_domestic = _load_and_merge_sheets(
                xl, SO_DOMESTIC_SHEET, PO_DOMESTIC_SHEET, '국내'
            )

            # 해외 데이터 로드 및 병합
            df_export = _load_and_merge_sheets(
                xl, SO_EXPORT_SHEET, PO_EXPORT_SHEET, '해외'
            )

        # concat: pandas가 자동으로 없는 컬럼에 NaN 채움
        dfs = [df for df in [df_domestic, df_export] if len(df) > 0]
        df = pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame()

        logger.info(f"총 {len(df)}건의 주문 데이터 로드 완료")
        return df

    # 기존 파일로 폴백
    if NOAH_PO_LISTS_FILE.exists():
        logger.info(f"데이터 로드 (Legacy): {NOAH_PO_LISTS_FILE.name}")
        with pd.ExcelFile(NOAH_PO_LISTS_FILE) as xl:
            df_domestic = pd.read_excel(xl, sheet_name=0)
            df_export = pd.read_excel(xl, sheet_name=1)

        df_domestic['_시트구분'] = '국내'
        df_export['_시트구분'] = '해외'

        # concat: pandas가 자동으로 없는 컬럼에 NaN 채움
        dfs = [df for df in [df_domestic, df_export] if len(df) > 0]
        df = pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame()

        logger.info(f"총 {len(df)}건의 주문 데이터 로드 완료")
        return df

    raise FileNotFoundError(
        f"소스 파일을 찾을 수 없습니다: {NOAH_SO_PO_DN_FILE} 또는 {NOAH_PO_LISTS_FILE}"
    )


def _find_data_by_id(
    df: pd.DataFrame,
    column_key: str,
    id_value: str,
    id_label: str,
    allow_multiple: bool = True,
) -> pd.Series | pd.DataFrame | None:
    """ID로 데이터 검색 (공통 로직)

    Args:
        df: 검색 대상 DataFrame
        column_key: COLUMN_ALIASES의 키 (예: 'order_no', 'dn_id')
        id_value: 검색할 ID 값
        id_label: 로그 메시지용 라벨 (예: '주문번호', 'DN_ID')
        allow_multiple: True면 다중 아이템 시 DataFrame 반환

    Returns:
        - 단일 아이템: pd.Series
        - 다중 아이템 (allow_multiple=True): pd.DataFrame
        - 없음: None
    """
    col = resolve_column(df.columns, column_key)
    if col is None:
        logger.error(f"{id_label} 컬럼을 찾을 수 없습니다.")
        return None

    mask = df[col] == id_value
    match_count = mask.sum()

    if match_count == 0:
        logger.warning(f"{id_label} '{id_value}'를 찾을 수 없습니다.")
        return None

    if allow_multiple and match_count > 1:
        logger.info(f"{id_label} '{id_value}': {match_count}개 아이템 발견 (다중 아이템)")
        return df[mask]

    logger.info(f"{id_label} '{id_value}': {'발견' if not allow_multiple else '단일 아이템'}")
    return df[mask].iloc[0]


def find_order_data(
    df: pd.DataFrame,
    order_no: str
) -> pd.Series | pd.DataFrame | None:
    """PO_ID (또는 RCK Order No.)로 주문 데이터 검색

    Args:
        df: 전체 주문 데이터
        order_no: 검색할 PO_ID (예: ND-0001, NO-0001)

    Returns:
        - 단일 아이템: pd.Series
        - 다중 아이템: pd.DataFrame
        - 없음: None
    """
    return _find_data_by_id(df, 'order_no', order_no, '주문번호')


def format_currency(value: float, currency: str = 'KRW') -> str:
    """통화 포맷팅

    Args:
        value: 금액
        currency: 통화 코드 (KRW 또는 USD)

    Returns:
        포맷팅된 통화 문자열 (예: "₩1,000,000" 또는 "$1,000.00")
    """
    if currency == 'KRW':
        return f"₩{value:,.0f}"
    return f"${value:,.2f}"


# === DN (납품) 데이터 로드 ===

def load_dn_data() -> pd.DataFrame:
    """DN_국내 데이터 로드 (SO 정보 보강)

    DN 시트의 DN_ID/SO_ID + Line item을 기준으로 SO 시트와 병합합니다.
    단, 수량/단가/품목(Item qty·Sales Unit Price·Item name)은 '주문' 값이 아니라
    '실제 납품' 값이 거래명세표의 정답이므로 DN_국내 자체 컬럼(Qty·Unit Price·Item)을
    우선 사용하고, DN 값이 비어 있을 때만 SO 값으로 보강합니다.
    (부분 납품·SO 한 라인을 여러 번에 나눠 출고하는 분할 납품 시 SO 주문 수량과 달라짐)

    Returns:
        DN 데이터 DataFrame (SO 정보 보강)

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
    """
    if not NOAH_SO_PO_DN_FILE.exists():
        raise FileNotFoundError(f"소스 파일을 찾을 수 없습니다: {NOAH_SO_PO_DN_FILE}")

    logger.info(f"DN 데이터 로드: {NOAH_SO_PO_DN_FILE.name}")
    with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
        # DN_국내 로드 (DN 고유 정보만: DN_ID, SO_ID, 납품일 등)
        df_dn = pd.read_excel(xl, sheet_name=DN_DOMESTIC_SHEET)
        # SO_국내에서 품목/금액/고객 정보 가져오기
        # Model code(고객 품번)는 문자열로 — 숫자로 읽히면 빈칸 섞인 열이 float이 되고 앞 0이 사라진다
        df_so = pd.read_excel(xl, sheet_name=SO_DOMESTIC_SHEET, dtype={'Model code': str})

    df_dn = df_dn[df_dn['DN_ID'].notna()].copy()
    so_cols = [
        'SO_ID',
        'Line item',            # 복합키용
        'Customer name',        # 고객명
        'Customer PO',          # PO No.
        'Model code',           # 고객 품번 — 거래명세표 품명 앞에 붙는다 (ts_generator.build_item_description)
        'Item name',            # 품목명
        'Item qty',             # 수량
        'Sales Unit Price',     # 판매단가
        'Total Sales',          # 총 판매금액
        'Business registration number',
        'Remarks',              # SO 비고 (호선명·현장명 — 거래명세표에 찍힌다. 내부 메모는 'Comment'라 안 가져온다)
    ]
    so_cols = [c for c in so_cols if c in df_so.columns]
    df_so_subset = df_so[so_cols].copy()
    # DN_국내에도 'Remarks'가 있지만 뜻이 다르다 — DN 쪽은 월합 세금계산서 문구,
    # SO 쪽은 호선명. suffix('_SO')에 맡기지 않고 'SO Remarks'로 명시 개명한다 —
    # suffix는 DN 컬럼 유무에 따라 이름이 달라져 소비처(ts_generator)가 헛짚게 된다.
    df_so_subset = df_so_subset.rename(columns={'Remarks': 'SO Remarks'})

    # Line item 존재 시 SO_ID + Line item 복합키로 join (PO 로딩과 동일 패턴)
    join_keys = ['SO_ID']
    if 'Line item' in df_so_subset.columns and 'Line item' in df_dn.columns:
        join_keys = ['SO_ID', 'Line item']
    else:
        # Line item 없으면 DN_ID 중복 제거 후 SO_ID만으로 join
        df_dn = df_dn.drop_duplicates(subset='DN_ID', keep='first')
        df_so_subset = df_so_subset.drop_duplicates(subset='SO_ID', keep='first')

    # 참조측(SO) 중복 제거 — 중복 (SO_ID, Line item)이 있으면 left merge가
    # DN 라인을 fan-out시켜 수량/금액이 이중 집계됨. 첫 행만 사용하고 경고.
    _dup = int(df_so_subset.duplicated(subset=join_keys).sum())
    if _dup:
        logger.warning(
            "%s: 중복 %s건 발견 (%s) — 첫 행만 사용 (fan-out 방지)",
            SO_DOMESTIC_SHEET, _dup, '+'.join(join_keys),
        )
        df_so_subset = df_so_subset.drop_duplicates(subset=join_keys, keep='first')

    df_merged = df_dn.merge(df_so_subset, on=join_keys, how='left', suffixes=('', '_SO'))

    # DN_국내가 '실제 납품' 라인(부분·분할 납품 반영)의 정답이다.
    # SO_국내의 Item qty/Sales Unit Price/Item name 은 '주문' 값이라,
    # 한 SO 라인을 여러 번에 나눠 출고하거나 일부만 납품하면 실제 납품량과 어긋난다
    # (예: SO line 9 주문 576 → DN 8 + 212 분할 납품, SO line 4 주문 70 → DN 36 부분 납품).
    # 따라서 DN 자체 컬럼을 우선하고, DN 값이 비어 있을 때만 SO 값으로 보강한다.
    _dn_priority = {
        'Item qty': 'Qty',                 # 수량
        'Sales Unit Price': 'Unit Price',  # 단가
        'Item name': 'Item',               # 품목명
    }
    for canonical_col, dn_col in _dn_priority.items():
        if dn_col in df_merged.columns and canonical_col in df_merged.columns:
            df_merged[canonical_col] = df_merged[dn_col].combine_first(df_merged[canonical_col])

    df_merged['_시트구분'] = '국내'
    df_merged['_문서유형'] = 'DN'

    logger.info(f"DN 데이터 {len(df_merged)}건 로드 완료")
    return df_merged


def find_dn_data(
    df: pd.DataFrame,
    dn_id: str
) -> pd.Series | pd.DataFrame | None:
    """DN_ID로 납품 데이터 검색

    Args:
        df: DN 데이터
        dn_id: 검색할 DN_ID (예: DN-2026-0001)

    Returns:
        - 단일 아이템: pd.Series
        - 다중 아이템: pd.DataFrame
        - 없음: None
    """
    return _find_data_by_id(df, 'dn_id', dn_id, 'DN_ID')


# === PMT (입금/선수금) 데이터 로드 ===

def load_pmt_data() -> pd.DataFrame:
    """PMT_국내 데이터 로드 (SO 정보 포함)

    PMT 시트와 SO 시트를 SO_ID로 조인하여 반환합니다.

    Returns:
        PMT 데이터 DataFrame (SO 정보 포함)

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
    """
    if not NOAH_SO_PO_DN_FILE.exists():
        raise FileNotFoundError(f"소스 파일을 찾을 수 없습니다: {NOAH_SO_PO_DN_FILE}")

    logger.info(f"PMT 데이터 로드: {NOAH_SO_PO_DN_FILE.name}")
    with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
        # PMT_국내 로드
        df_pmt = pd.read_excel(xl, sheet_name=PMT_DOMESTIC_SHEET)
        # SO_국내에서 거래명세표에 필요한 모든 정보 가져오기
        df_so = pd.read_excel(xl, sheet_name=SO_DOMESTIC_SHEET)

    df_pmt = df_pmt[df_pmt['선수금_ID'].notna()].copy()
    # 선수금_ID 중복 제거 (선수금_ID는 고유해야 함)
    df_pmt = df_pmt.drop_duplicates(subset='선수금_ID', keep='first')
    so_cols = [
        'SO_ID',
        'Customer name',        # 고객명
        'Customer PO',          # PO No.
        'Item name',            # 품목명
        'Item qty',             # 수량
        'Sales Unit Price',     # 판매단가
        'Total Sales',          # 총 판매금액
        'Business registration number',
    ]
    so_cols = [c for c in so_cols if c in df_so.columns]
    # 목록 표시용이므로 SO_ID별 첫 행만 사용 (고객명 등 대표 정보만 필요)
    # 실제 ADV 처리는 load_so_for_advance()에서 전체 아이템 로드
    df_so_subset = df_so[so_cols].drop_duplicates(subset='SO_ID', keep='first')

    # SO_ID로 조인
    df_merged = df_pmt.merge(df_so_subset, on='SO_ID', how='left', suffixes=('', '_SO'))
    df_merged['_시트구분'] = '국내'
    df_merged['_문서유형'] = 'PMT'

    logger.info(f"PMT 데이터 {len(df_merged)}건 로드 완료")
    return df_merged


def find_pmt_data(
    df: pd.DataFrame,
    advance_id: str
) -> pd.Series | None:
    """선수금_ID로 입금 데이터 검색

    Args:
        df: PMT 데이터
        advance_id: 검색할 선수금_ID (예: ADV_2026-0001)

    Returns:
        - pd.Series (항상 단일 건)
        - 없음: None
    """
    return _find_data_by_id(df, 'advance_id', advance_id, '선수금_ID', allow_multiple=False)


# === SO (Sales Order) 데이터 로드 (선수금용) ===

def load_so_for_advance(advance_id: str) -> tuple[pd.Series, pd.DataFrame] | None:
    """선수금_ID로 SO 아이템 데이터 로드

    PMT_국내에서 선수금_ID로 SO_ID를 찾고,
    SO_국내에서 해당 SO의 모든 아이템을 반환합니다.

    Args:
        advance_id: 선수금_ID (예: ADV_2026-0008)

    Returns:
        - (pmt_data, so_items_df): PMT 정보와 SO 아이템 DataFrame
        - None: 찾을 수 없는 경우
    """
    if not NOAH_SO_PO_DN_FILE.exists():
        raise FileNotFoundError(f"소스 파일을 찾을 수 없습니다: {NOAH_SO_PO_DN_FILE}")

    with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
        # 1. PMT_국내에서 선수금_ID로 SO_ID 찾기
        df_pmt = pd.read_excel(xl, sheet_name=PMT_DOMESTIC_SHEET)
        # 2. SO_국내 로드 (Model code = 고객 품번은 문자열로 — load_dn_data와 같은 이유)
        df_so = pd.read_excel(xl, sheet_name=SO_DOMESTIC_SHEET, dtype={'Model code': str})

    df_pmt = df_pmt[df_pmt['선수금_ID'].notna()].copy()

    pmt_row = df_pmt[df_pmt['선수금_ID'] == advance_id]
    if len(pmt_row) == 0:
        logger.warning(f"선수금_ID '{advance_id}'를 찾을 수 없습니다.")
        return None

    pmt_data = pmt_row.iloc[0]
    so_id = pmt_data['SO_ID']
    logger.info(f"선수금_ID '{advance_id}' -> SO_ID: {so_id}")

    # SO_국내에서 해당 SO_ID의 모든 아이템 가져오기
    so_items = df_so[df_so['SO_ID'] == so_id].copy()

    if len(so_items) == 0:
        logger.warning(f"SO_ID '{so_id}'에 해당하는 SO 데이터를 찾을 수 없습니다.")
        return None

    # SO 아이템에 PMT 정보 추가 (선수금_ID)
    so_items['선수금_ID'] = advance_id
    so_items['_시트구분'] = '국내'
    so_items['_문서유형'] = 'ADV'

    logger.info(f"SO_ID '{so_id}': {len(so_items)}개 아이템 발견")
    return pmt_data, so_items


# === SO 해외 데이터 로드 (Proforma Invoice / Commercial Invoice용) ===

def _warn_if_no_model_column(df_so: pd.DataFrame) -> None:
    """SO_해외에 모델 번호 열이 없으면 경고 — 열 이름이 또 바뀌었다는 신호다

    모델 번호가 없어도 문서는 멀쩡히 만들어져서(품목명만 찍힌다) 아무도 모른다 —
    2026-11-17에 `Model number`가 `Model code`로 바뀐 뒤 11/20~11/30 OC가 모델 번호 없이
    만들어졌다. PI·OC·CI·PL·COO가 모두 이 두 로더로 SO_해외를 읽으므로 여기 한 곳에서 본다.
    """
    if resolve_column(df_so.columns, 'model') is None:
        logger.warning(
            f"[경고] {SO_EXPORT_SHEET}에 모델 번호 열이 없습니다 — 품목명 앞 모델 번호 없이 만듭니다. "
            f"열 이름이 바뀌었으면 config.COLUMN_ALIASES['model']에 추가하세요 "
            f"(찾는 이름: {', '.join(COLUMN_ALIASES['model'])})"
        )


def load_so_export_data() -> pd.DataFrame:
    """SO_해외 데이터 로드

    Returns:
        SO_해외 DataFrame

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
    """
    if not NOAH_SO_PO_DN_FILE.exists():
        raise FileNotFoundError(f"소스 파일을 찾을 수 없습니다: {NOAH_SO_PO_DN_FILE}")

    logger.info(f"SO 해외 데이터 로드: {NOAH_SO_PO_DN_FILE.name}")
    with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
        # SO_해외 로드 (Model 컬럼을 문자열로 읽어 앞 0 보존)
        df_so = pd.read_excel(
            xl,
            sheet_name=SO_EXPORT_SHEET,
            dtype={'Model': str, 'Model number': str, 'Model code': str}
        )

    df_so = df_so[df_so['SO_ID'].notna()].copy()
    df_so['_시트구분'] = '해외'
    _warn_if_no_model_column(df_so)

    logger.info(f"SO 해외 데이터 {len(df_so)}건 로드 완료")
    return df_so


def find_so_export_data(
    df: pd.DataFrame,
    so_id: str
) -> pd.Series | pd.DataFrame | None:
    """SO_ID로 해외 SO 데이터 검색

    Args:
        df: SO 해외 데이터
        so_id: 검색할 SO_ID (예: SOO-2026-0001)

    Returns:
        - 단일 아이템: pd.Series
        - 다중 아이템: pd.DataFrame
        - 없음: None
    """
    return _find_data_by_id(df, 'so_id', so_id, 'SO_ID')


# === Customer_국내 데이터 로드 (거래명세표 메일 발송용) ===

# 사업자등록번호 자릿수 — 조회어가 번호인지 이름인지 가르는 기준.
# 거래처를 사람이 손으로 지정하는 CLI가 여럿(`delivery_status.py`, `create_ts.py`)이라
# 판정 기준이 갈리면 같은 조회어가 CLI마다 다르게 풀린다.
BIZ_NO_MIN_DIGITS: int = 8


def normalize_biz_no(value: Any) -> str:
    """사업자번호를 숫자만 남긴 형태로 정규화

    '220-81-21175', '220 81 21175', 2208121175(숫자로 읽힌 경우) 모두
    '2208121175'로 맞춰 하이픈 유무·서식 차이로 조인이 깨지는 것을 막습니다.

    Args:
        value: 사업자번호 (문자열/숫자/NaN)

    Returns:
        숫자만 남은 사업자번호 (빈 값이면 '')
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ''
    text = str(value).strip()
    if not text or text.lower() == 'nan':
        return ''
    # 숫자로 읽혀 '2208121175.0'이 된 경우 소수부 제거
    if text.endswith('.0') and text[:-2].isdigit():
        text = text[:-2]
    return ''.join(ch for ch in text if ch.isdigit())


def normalize_customer_code(value: Any) -> str:
    """해외 고객코드를 조인 가능한 형태로 정규화

    'C-0054', ' c-0054 ' 모두 'C-0054'로 맞춥니다. 사업자번호와 달리 문자가 섞여
    있으므로 숫자만 남길 수 없고, 공백 제거 + 대문자화가 전부입니다.

    Args:
        value: 고객코드 (문자열/NaN)

    Returns:
        정규화된 고객코드 (빈 값이면 '')
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ''
    text = str(value).strip().upper()
    if not text or text == 'NAN':
        return ''
    return text


def _load_customer_master(
    sheet_name: str,
    key_alias: str,
    norm_column: str,
    normalizer: Callable[[Any], str],
    key_label: str,
) -> pd.DataFrame:
    """고객 마스터 시트 로드 (조인키 정규화 + 중복 제거)

    국내(사업자번호)와 해외(고객코드)가 **조인키만 다르고 나머지가 같아서** 한 곳에 둔다.
    복사해 두면 한쪽만 고쳐지고, 그 갈라짐은 "이 거래처만 메일이 안 나간다"로 뒤늦게 드러난다.

    Args:
        sheet_name: 읽을 시트 이름
        key_alias: 조인키 컬럼의 COLUMN_ALIASES 키
        norm_column: 정규화 결과를 담을 컬럼명
        normalizer: 조인키 정규화 함수
        key_label: 오류/경고 메시지에 쓸 조인키 이름

    Returns:
        마스터 DataFrame (`norm_column` 추가)

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
        ValueError: 시트에 조인키 컬럼이 없는 경우
    """
    if not NOAH_SO_PO_DN_FILE.exists():
        raise FileNotFoundError(f"소스 파일을 찾을 수 없습니다: {NOAH_SO_PO_DN_FILE}")

    logger.info(f"{sheet_name} 데이터 로드: {NOAH_SO_PO_DN_FILE.name}")
    with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
        df = pd.read_excel(xl, sheet_name=sheet_name)

    key_col = resolve_column(df.columns, key_alias)
    if key_col is None:
        raise ValueError(
            f"'{sheet_name}' 시트에서 {key_label} 컬럼을 찾을 수 없습니다. "
            f"현재 컬럼: {list(df.columns)}"
        )

    df = df.copy()
    df[norm_column] = df[key_col].map(normalizer)
    df = df[df[norm_column] != ''].copy()

    # 조인키 중복: 첫 행 사용 + 경고 (거래처별 메일이 다르면 육안 확인 필요)
    dup_mask = df[norm_column].duplicated(keep=False)
    if dup_mask.any():
        dup_keys = sorted(df.loc[dup_mask, norm_column].unique())
        logger.warning(
            f"{sheet_name} {key_label} 중복 {len(dup_keys)}건 (첫 행 사용): {dup_keys}"
        )
    df = df.drop_duplicates(subset=norm_column, keep='first')

    logger.info(f"{sheet_name} {len(df)}건 로드 완료")
    return df


def load_customer_domestic() -> pd.DataFrame:
    """Customer_국내 마스터 로드 (사업자번호 정규화 + 중복 제거)

    거래명세표·납기현황 메일 수신자 조회에 사용됩니다.
    사업자번호가 중복된 거래처는 첫 행만 남기고 경고를 남깁니다.

    Returns:
        Customer_국내 DataFrame ('_사업자번호_정규화' 컬럼 추가)

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
        ValueError: 시트에 사업자번호 컬럼이 없는 경우
    """
    return _load_customer_master(
        sheet_name=CUSTOMER_DOMESTIC_SHEET,
        key_alias='biz_no',
        norm_column='_사업자번호_정규화',
        normalizer=normalize_biz_no,
        key_label='사업자번호',
    )


def load_customer_overseas() -> pd.DataFrame:
    """Customer_해외 마스터 로드 (고객코드 정규화 + 중복 제거)

    Order Confirmation 메일 수신자 조회에 사용됩니다.

    **조인키가 국내와 다르다.** 해외는 사업자번호가 없어 고객코드로 맞물린다 —
    `SO_해외`의 'Business registration number' 컬럼에 실제로는 `C-0054` 같은
    고객코드가 들어 있고, 이것이 `Customer_해외.C-code by 해외`와 짝이다
    (컬럼 이름만 국내와 같을 뿐 내용이 다르다).

    Returns:
        Customer_해외 DataFrame ('_고객코드_정규화' 컬럼 추가)

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
        ValueError: 시트에 고객코드 컬럼이 없는 경우
    """
    return _load_customer_master(
        sheet_name=CUSTOMER_EXPORT_SHEET,
        key_alias='customer_code',
        norm_column='_고객코드_정규화',
        normalizer=normalize_customer_code,
        key_label='고객코드',
    )


# === SO 해외 + Customer_해외 데이터 로드 (Order Confirmation용) ===

def load_so_export_with_customer() -> pd.DataFrame:
    """SO_해외 + Customer_해외 JOIN 데이터 로드

    SO_해외에 Customer_해외의 Bill to, Payment terms를 JOIN합니다.
    Order Confirmation 생성에 사용됩니다.

    Returns:
        SO_해외 DataFrame (Customer 정보 포함)

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
    """
    if not NOAH_SO_PO_DN_FILE.exists():
        raise FileNotFoundError(f"소스 파일을 찾을 수 없습니다: {NOAH_SO_PO_DN_FILE}")

    logger.info(f"SO 해외 + Customer 데이터 로드: {NOAH_SO_PO_DN_FILE.name}")
    with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
        df_so = pd.read_excel(
            xl,
            sheet_name=SO_EXPORT_SHEET,
            dtype={'Model': str, 'Model number': str, 'Model code': str}
        )
        df_cust = pd.read_excel(xl, sheet_name=CUSTOMER_EXPORT_SHEET)

    df_so = df_so[df_so['SO_ID'].notna()].copy()
    _warn_if_no_model_column(df_so)

    # Customer_해외에서 필요한 컬럼만 추출 (고객코드 중복 제거)
    cust_cols = ['C-code by 해외', 'Bill to 1', 'Bill to 2', 'Bill to 3', 'Payment terms']
    cust_cols = [c for c in cust_cols if c in df_cust.columns]
    df_cust_subset = df_cust[cust_cols].drop_duplicates(
        subset='C-code by 해외', keep='first',
    )

    # SO_해외 → Customer_해외 JOIN (고객코드)
    so_cust_code_col = resolve_column(df_so.columns, 'customer_code')
    if so_cust_code_col and 'C-code by 해외' in df_cust_subset.columns:
        df_so = df_so.merge(
            df_cust_subset,
            left_on=so_cust_code_col,
            right_on='C-code by 해외',
            how='left',
            suffixes=('', '_CUST'),
        )
    else:
        logger.warning(f"Customer JOIN 실패: so_cust_code_col={so_cust_code_col}")

    df_so['_시트구분'] = '해외'
    df_so['_문서유형'] = 'OC'

    logger.info(f"SO 해외 + Customer 데이터 {len(df_so)}건 로드 완료")
    return df_so


# === DN 해외 데이터 로드 (Final Invoice용) ===

def load_dn_export_data() -> pd.DataFrame:
    """DN_해외 데이터 로드 (SO_해외 + Customer_해외 JOIN)

    3시트 JOIN: DN_해외 → SO_해외(SO_ID) → Customer_해외(고객코드)
    Bill to 1/2/3, Payment terms, Customer country 컬럼이 추가됩니다.

    Returns:
        DN 해외 데이터 DataFrame (고객 청구 주소 포함)

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
    """
    if not NOAH_SO_PO_DN_FILE.exists():
        raise FileNotFoundError(f"소스 파일을 찾을 수 없습니다: {NOAH_SO_PO_DN_FILE}")

    logger.info(f"DN 해외 데이터 로드: {NOAH_SO_PO_DN_FILE.name}")
    with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
        # 1. DN_해외 로드
        df_dn = pd.read_excel(xl, sheet_name=DN_EXPORT_SHEET)
        # 2. SO_해외 로드 (고객코드 추출용)
        df_so = pd.read_excel(xl, sheet_name=SO_EXPORT_SHEET)
        # 3. Customer_해외 로드 (Bill to, Payment terms)
        df_cust = pd.read_excel(xl, sheet_name=CUSTOMER_EXPORT_SHEET)

    # DN_ID가 있는 행만 사용
    df_dn = df_dn[df_dn['DN_ID'].notna()].copy()

    # SO_해외에서 가져올 컬럼 (SO가 Single Source of Truth인 필드)
    # 고객코드 컬럼명은 시트마다 다를 수 있으므로 resolve_column()으로 동적 탐지
    so_cust_code_col = resolve_column(df_so.columns, 'customer_code')
    so_code_cols = ['SO_ID', 'Customer PO', 'PO receipt date', 'Currency', 'Incoterms', 'EXW NOAH']
    if so_cust_code_col:
        so_code_cols.insert(1, so_cust_code_col)
    so_code_cols = [c for c in so_code_cols if c in df_so.columns]
    df_so_codes = df_so[so_code_cols].drop_duplicates(subset='SO_ID', keep='first')

    # DN_해외에 동일 컬럼명이 있으면 merge 전에 제거 (SO 값을 우선 사용)
    # SO_ID는 JOIN 키이므로 제외
    overlap_cols = [c for c in so_code_cols if c != 'SO_ID' and c in df_dn.columns]
    if overlap_cols:
        df_dn.drop(columns=overlap_cols, inplace=True)
        logger.debug(f"DN-SO 컬럼 충돌 해소 (SO 우선): {overlap_cols}")

    # DN_해외 + SO_해외 JOIN (SO_ID)
    df_dn = df_dn.merge(df_so_codes, on='SO_ID', how='left')

    # Customer_해외에서 필요한 컬럼만 추출 (고객코드 중복 제거)
    cust_cols = ['C-code by 해외', 'Bill to 1', 'Bill to 2', 'Bill to 3', 'Payment terms', 'Country']
    cust_cols = [c for c in cust_cols if c in df_cust.columns]
    # 'Country'는 이름이 너무 일반적이라 별칭(`customer_country`)이 받는 이름으로 바꿔 싣는다
    # (COO의 Country of Destination — Bill to 3은 거래처마다 국가가 아닌 주소 끝줄이기도 하다)
    df_cust_subset = df_cust[cust_cols].drop_duplicates(
        subset='C-code by 해외', keep='first',
    ).rename(columns={'Country': 'Customer country'})

    # DN_해외+SO → Customer_해외 JOIN (고객코드)
    # 고객코드 컬럼명을 동적으로 찾기 (Business registration number, C-code by 해외 등)
    dn_cust_code_col = resolve_column(df_dn.columns, 'customer_code')
    if dn_cust_code_col and 'C-code by 해외' in df_cust_subset.columns:
        df_dn = df_dn.merge(
            df_cust_subset,
            left_on=dn_cust_code_col,
            right_on='C-code by 해외',
            how='left',
            suffixes=('', '_CUST'),
        )
    else:
        logger.warning(f"Customer JOIN 실패: dn_cust_code_col={dn_cust_code_col}")

    df_dn['_시트구분'] = '해외'
    df_dn['_문서유형'] = 'FI'

    logger.info(f"DN 해외 데이터 {len(df_dn)}건 로드 완료 (Customer JOIN 포함)")
    return df_dn


def find_dn_export_data(
    df: pd.DataFrame,
    dn_id: str
) -> pd.Series | pd.DataFrame | None:
    """DN_ID로 해외 DN 데이터 검색

    Args:
        df: DN 해외 데이터
        dn_id: 검색할 DN_ID (예: DNO-2026-0001)

    Returns:
        - 단일 아이템: pd.Series
        - 다중 아이템: pd.DataFrame
        - 없음: None
    """
    return _find_data_by_id(df, 'dn_id', dn_id, 'DN_ID (해외)')


# === 동적 사양/옵션 필드 추출 ===

# 캐시: 시트별 필드 목록 저장
_spec_option_fields_cache: dict[str, tuple[list[str], list[str]]] = {}


def get_spec_option_fields(
    sheet_type: str = '국내',
    force_reload: bool = False,
) -> tuple[list[str], list[str]]:
    """PO 시트에서 동적으로 사양/옵션 필드 추출

    META_COLUMNS에 정의된 메타 컬럼을 제외한 나머지를
    SPEC_START_COLUMN ~ Status 전까지 → SPEC_FIELDS
    OPTION_START_COLUMN ~ 끝까지 → OPTION_FIELDS
    로 분류합니다.

    Args:
        sheet_type: '국내' 또는 '해외'
        force_reload: True이면 캐시 무시하고 다시 로드

    Returns:
        (spec_fields, option_fields) 튜플
    """
    # 캐시 확인
    if not force_reload and sheet_type in _spec_option_fields_cache:
        return _spec_option_fields_cache[sheet_type]

    # 시트명 결정
    po_sheet = PO_DOMESTIC_SHEET if sheet_type == '국내' else PO_EXPORT_SHEET

    try:
        if not NOAH_SO_PO_DN_FILE.exists():
            logger.warning(f"데이터 파일 없음, 기본 필드 사용: {NOAH_SO_PO_DN_FILE}")
            return list(SPEC_FIELDS), list(OPTION_FIELDS)

        # PO 시트 컬럼 목록 가져오기
        with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
            df = pd.read_excel(xl, sheet_name=po_sheet, nrows=0)  # 헤더만 읽기
            columns = list(df.columns)

        # 마커 컬럼 위치 찾기
        spec_start_idx = None
        option_start_idx = None

        for idx, col in enumerate(columns):
            if col == SPEC_START_COLUMN:
                spec_start_idx = idx
            elif col == OPTION_START_COLUMN:
                option_start_idx = idx

        if spec_start_idx is None or option_start_idx is None:
            logger.warning("마커 컬럼을 찾을 수 없음, 기본 필드 사용")
            return list(SPEC_FIELDS), list(OPTION_FIELDS)

        # SPEC: spec_start_idx ~ option_start_idx 전까지 (META 제외)
        # OPTION: option_start_idx ~ 끝까지 (META 제외)
        spec_fields = []
        option_fields = []

        for idx, col in enumerate(columns):
            if col in META_COLUMNS:
                continue

            if spec_start_idx <= idx < option_start_idx:
                spec_fields.append(col)
            elif idx >= option_start_idx:
                option_fields.append(col)

        logger.info(f"동적 필드 추출 완료 ({sheet_type}): SPEC {len(spec_fields)}개, OPTION {len(option_fields)}개")

        # 캐시 저장
        _spec_option_fields_cache[sheet_type] = (spec_fields, option_fields)

        return spec_fields, option_fields

    except Exception as e:
        logger.warning(f"동적 필드 추출 실패: {e}, 기본 필드 사용")
        return list(SPEC_FIELDS), list(OPTION_FIELDS)


# === Weight 데이터 로드 ===

def load_weight_data() -> pd.DataFrame:
    """Weight 시트 데이터 로드

    Returns:
        Weight DataFrame (ITEM, WEIGHT 컬럼 포함)

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
        ValueError: Weight 시트가 없는 경우
    """
    if not NOAH_SO_PO_DN_FILE.exists():
        raise FileNotFoundError(f"소스 파일을 찾을 수 없습니다: {NOAH_SO_PO_DN_FILE}")

    logger.info(f"Weight 데이터 로드: {NOAH_SO_PO_DN_FILE.name}")
    with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
        if WEIGHT_SHEET not in xl.sheet_names:
            raise ValueError(f"'{WEIGHT_SHEET}' 시트를 찾을 수 없습니다.")
        df = pd.read_excel(xl, sheet_name=WEIGHT_SHEET)

    logger.info(f"Weight 데이터 {len(df)}건 로드 완료")
    return df


def build_model_weight_map() -> dict[str, float]:
    """Weight 시트 MODEL 코드 → WEIGHT 매핑 (대문자 정규화 키)

    Weight 시트의 MODEL 단축코드(예: '006IM', '005LP')를 key,
    WEIGHT 를 value 로 dict 생성. 시트가 없거나 로드 실패 시 빈 dict 반환.

    Returns:
        {model_code_upper: weight_value} 딕셔너리
    """
    try:
        df = load_weight_data()
    except (FileNotFoundError, ValueError) as e:
        logger.warning(f"Weight 데이터 로드 실패 (빈 매핑 반환): {e}")
        return {}

    # MODEL, WEIGHT 컬럼 찾기 (대소문자 무관)
    model_col = None
    weight_col = None
    for col in df.columns:
        col_lower = col.strip().lower()
        if col_lower == 'model':
            model_col = col
        elif col_lower == 'weight':
            weight_col = col

    if model_col is None or weight_col is None:
        logger.warning(f"Weight 시트에 MODEL/WEIGHT 컬럼 없음: {list(df.columns)}")
        return {}

    valid = df[[model_col, weight_col]].dropna(subset=[model_col, weight_col])
    weight_map: dict[str, float] = {}
    for code, wt in zip(valid[model_col], valid[weight_col]):
        key = str(code).strip().upper()
        try:
            weight_map[key] = float(wt)
        except (ValueError, TypeError):
            continue
    logger.info(f"Weight MODEL 매핑 {len(weight_map)}건 생성 완료")
    return weight_map


# === PO 해외 로드 + Net Weight 매핑 (Packing List) ===

_NA_SA_PREFIX = re.compile(r'^(NA|SA)')


def normalize_line_item(value: Any) -> str:
    """Line item 값 정규화 (1.0 → '1', 공백 제거)

    pandas 가 시트에 따라 Line item 을 int / float 로 다르게 읽어
    조인 키가 어긋나는 것을 방지합니다.
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ''
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    s = str(value).strip()
    if s.endswith('.0') and s[:-2].isdigit():
        return s[:-2]
    return s


def _po_base_code(model: Any) -> str:
    """PO Model → Weight MODEL base 코드 (NA/SA 접두어 제거, 대문자)

    예: 'NA006' → '006', 'SA005L' → '005L', 'SR05' → 'SR05'
    """
    m = str(model).strip().upper()
    return _NA_SA_PREFIX.sub('', m)


def resolve_weight_code(
    model: Any,
    y_options: list[str],
    model_weight_map: dict[str, float],
) -> tuple[float | None, str | None]:
    """Model + Y옵션으로 Weight 단위중량 해결

    매칭 순서:
      1. (LCU + PCU+PIU 동시) 결합코드 base+'LP'
      2. 우선순위 최상위 단일 옵션 → base+접미사
      3. base 코드 (옵션 무시 폴백)
      4. 원본 Model 코드 (NA/SA 미제거 케이스 대비)

    LCU 'L' 이중 인코딩 방지: 'SA005L' 처럼 Model명에 이미 LCU('L')가
    들어 있는데 옵션열 LCU=Y 까지 중복으로 체크된 경우, 옵션 쪽 LCU를
    버려 'L' 이 두 번 붙은 엉터리 코드(`005LLP` 등)를 만들지 않는다.

    Args:
        model: PO Model 값 (예: 'NA006')
        y_options: Y 로 체크된 옵션 컬럼명 리스트
        model_weight_map: build_model_weight_map() 결과

    Returns:
        (weight, matched_code) — 못 찾으면 (None, None)
    """
    base = _po_base_code(model)
    if not base:
        return None, None

    # 무게 영향 옵션만, 우선순위 순서로
    wopts = [o for o in WEIGHT_OPTION_PRIORITY if o in y_options]

    # Model명이 이미 'L'(LCU)로 끝나면 옵션열 LCU=Y 는 중복 표기 → 제거
    base_has_lcu = base.endswith('L')
    if base_has_lcu and 'LCU' in wopts:
        wopts = [o for o in wopts if o != 'LCU']

    candidates: list[str] = []
    # LCU + PCU+PIU 결합코드 …LP — Model명에 'L' 미포함일 때만 별도 생성.
    # 'L' 포함 시엔 아래 옵션 루프의 base+'P'(= …LP) 가 곧 결합코드가 된다.
    if 'LCU' in wopts and 'PCU+PIU' in wopts and not base_has_lcu:
        candidates.append(base + 'LP')
    for o in wopts:
        candidates.append(base + WEIGHT_OPTION_SUFFIX[o])
    candidates.append(base)
    candidates.append(str(model).strip().upper())

    for code in candidates:
        if code in model_weight_map:
            return model_weight_map[code], code
    return None, None


def load_po_export_data() -> pd.DataFrame:
    """PO_해외 데이터 로드 (Model + 옵션 컬럼 포함)

    Packing List Net Weight 매핑에 사용됩니다.
    Model 컬럼은 문자열로 읽어 코드 형태를 보존합니다.

    Returns:
        PO_해외 DataFrame (PO_ID 가 있는 행만)

    Raises:
        FileNotFoundError: 소스 파일이 없는 경우
    """
    if not NOAH_SO_PO_DN_FILE.exists():
        raise FileNotFoundError(f"소스 파일을 찾을 수 없습니다: {NOAH_SO_PO_DN_FILE}")

    logger.info(f"PO 해외 데이터 로드: {NOAH_SO_PO_DN_FILE.name}")
    with pd.ExcelFile(NOAH_SO_PO_DN_FILE) as xl:
        df_po = pd.read_excel(xl, sheet_name=PO_EXPORT_SHEET, dtype={'Model': str})

    if 'PO_ID' in df_po.columns:
        df_po = df_po[df_po['PO_ID'].notna()].copy()

    logger.info(f"PO 해외 데이터 {len(df_po)}건 로드 완료")
    return df_po


def build_po_line_weight_map() -> dict[tuple[str, str], float]:
    """PO_해외 기반 (SO_ID, Line item) → Net Weight(단위중량) 매핑

    각 PO 라인의 Model + Y옵션을 Weight 시트와 매칭하여 단위중량을 구합니다.
    매칭 실패 시 base Model 무게로 폴백하며, 그것도 없으면 제외됩니다.
    동일 (SO_ID, Line item) 이 중복되면 첫 행을 사용합니다.

    Returns:
        {(so_id, line_item): weight} 딕셔너리
    """
    model_weight_map = build_model_weight_map()
    if not model_weight_map:
        return {}

    try:
        df_po = load_po_export_data()
    except FileNotFoundError as e:
        logger.warning(f"PO 해외 로드 실패 (빈 Weight 매핑 반환): {e}")
        return {}

    model_col = resolve_column(df_po.columns, 'model')
    if model_col is None or 'SO_ID' not in df_po.columns or 'Line item' not in df_po.columns:
        logger.warning("PO 해외에 Model/SO_ID/Line item 컬럼 없음 — Weight 매핑 건너뜀")
        return {}

    # 무게 영향 옵션 컬럼 중 실제 존재하는 것
    opt_cols = [o for o in WEIGHT_OPTION_SUFFIX if o in df_po.columns]

    line_map: dict[tuple[str, str], float] = {}
    unmatched: list[str] = []
    for _, row in df_po.iterrows():
        model = row[model_col]
        if model is None or pd.isna(model) or str(model).strip() == '':
            continue
        so_id, line_item = row['SO_ID'], row['Line item']
        if pd.isna(so_id) or pd.isna(line_item):
            continue
        key = (str(so_id).strip(), normalize_line_item(line_item))
        if key in line_map:
            continue  # 중복 (SO_ID, Line item) — 첫 행 우선

        y_opts = [c for c in opt_cols if str(row.get(c, '')).strip().upper() == 'Y']
        weight, _code = resolve_weight_code(model, y_opts, model_weight_map)
        if weight is not None:
            line_map[key] = weight
        else:
            unmatched.append(f"{key[0]}#{key[1]}({model})")

    if unmatched:
        logger.warning(
            f"Weight 미매칭 {len(unmatched)}건 (비표준 Model 등): "
            f"{', '.join(unmatched[:10])}"
        )
    logger.info(f"PO 라인 Weight 매핑 {len(line_map)}건 생성 완료")
    return line_map
