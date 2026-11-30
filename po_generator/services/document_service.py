"""
문서 생성 서비스
================

PO, 거래명세표, PI 등 문서 생성을 오케스트레이션하는 서비스입니다.
CLI에서 비즈니스 로직을 분리하여 재사용 가능하게 합니다.
"""

from __future__ import annotations

import logging
from pathlib import Path

import pandas as pd

from po_generator.config import (
    OUTPUT_DIR,
    TS_OUTPUT_DIR,
    PI_OUTPUT_DIR,
    CI_OUTPUT_DIR,
    FI_OUTPUT_DIR,
    PL_OUTPUT_DIR,
    OC_OUTPUT_DIR,
    COO_OUTPUT_DIR,
    TS_TEMPLATE_FILE,
    PI_TEMPLATE_FILE,
    CI_TEMPLATE_FILE,
    FI_TEMPLATE_FILE,
    PL_TEMPLATE_FILE,
    OC_TEMPLATE_FILE,
    COO_TEMPLATE_FILE,
    DEFAULT_HS_CODE,
)
from po_generator.utils import (
    get_value,
    resolve_column,
    build_po_line_weight_map,
    normalize_line_item,
)
from po_generator.hs_code import OS_NAME_COLUMN, enrich_hs_codes, is_hs_line_customer
from po_generator.validators import validate_order_data, validate_multiple_items
from po_generator.history import check_duplicate_order, save_to_history
from po_generator.excel_generator import create_po_workbook
from po_generator.ts_generator import create_ts_xlwings
from po_generator.pi_generator import create_pi_xlwings
from po_generator.ci_generator import create_ci_xlwings
from po_generator.fi_generator import create_fi_xlwings, resolve_invoice_date
from po_generator.fi_invoice import (
    build_fi_references,
    check_invoice_lines,
    invoice_numbers,
    unique_texts,
)
from po_generator.pl_generator import create_pl_xlwings
from po_generator.oc_generator import create_oc_xlwings
from po_generator.coo_generator import create_coo_xlwings
from po_generator.mailer import export_pdf
from po_generator.cli_common import generate_output_filename, validate_output_path
from po_generator.services.result import DocumentResult, GenerationStatus
from po_generator.services.finder_service import FinderService, OrderData

logger = logging.getLogger(__name__)


class DocumentService:
    """문서 생성 오케스트레이터

    PO, 거래명세표, PI 등의 문서 생성 비즈니스 로직을 담당합니다.
    CLI에서 이 서비스를 호출하여 문서를 생성합니다.

    Usage:
        service = DocumentService()
        result = service.generate_po('ND-0001')
        if result.success:
            print(f"생성 완료: {result.output_file}")
        else:
            print(f"실패: {result.message}")
    """

    def __init__(self, finder: FinderService | None = None):
        """
        Args:
            finder: FinderService 인스턴스 (없으면 새로 생성)
        """
        self._finder = finder or FinderService()

    @property
    def finder(self) -> FinderService:
        """FinderService 인스턴스"""
        return self._finder

    def _enrich_from_so_lines(self, order_data: OrderData) -> pd.DataFrame:
        """DN 아이템에 SO_해외의 라인 단위 컬럼 추가 (Model number/Model code/OS name)

        SO_ID + Line item 복합키로 매칭합니다.
        DN에 여러 SO_ID가 섞여 있어도 모든 아이템을 매칭합니다.
        매칭 실패 시 원본 데이터를 그대로 반환합니다.

        `OS name`은 라인별 HS CODE 판정의 1차 근거다 (Noah NA/SA/SR/MS = 액추에이터).
        DN에는 없고 SO에만 있어서 여기서 끌어온다 — 해외 DN 810줄 전수 매칭 확인
        (2026-09-02 실측).
        """
        items_df = order_data.all_items

        # DN에 SO_ID가 없으면 스킵
        so_id_col = resolve_column(items_df.columns, 'so_id')
        if not so_id_col:
            return items_df

        # DN에 포함된 모든 SO_ID 수집
        so_ids = items_df[so_id_col].dropna().unique().tolist()
        if not so_ids:
            return items_df

        try:
            df_so = self._finder.load_so_export_data()
            so_items = df_so[df_so['SO_ID'].isin(so_ids)]
            if so_items.empty:
                return items_df

            # Line item 컬럼 확인
            dn_line_col = 'Line item' if 'Line item' in items_df.columns else None
            so_line_col = 'Line item' if 'Line item' in so_items.columns else None

            if not (dn_line_col and so_line_col):
                logger.debug("Line item 컬럼 없음 — Model 보강 건너뜀")
                return items_df

            # SO_ID + Line item → Model number / Model code 매핑
            model_col = 'Model number' if 'Model number' in so_items.columns else None
            model_code_col = resolve_column(so_items.columns, 'model_code')

            if not model_col and not model_code_col and OS_NAME_COLUMN not in so_items.columns:
                return items_df

            # 복합키 생성 (SO_ID + Line item)
            so_items = so_items.copy()
            so_items['_join_key'] = so_items['SO_ID'].astype(str) + '_' + so_items[so_line_col].astype(str)

            items_df = items_df.copy()
            items_df['_join_key'] = items_df[so_id_col].astype(str) + '_' + items_df[dn_line_col].astype(str)

            if model_col:
                model_map = dict(zip(so_items['_join_key'], so_items[model_col]))
                items_df['Model number'] = items_df['_join_key'].map(model_map)
                logger.debug(f"Model number 보강 완료: {items_df['Model number'].notna().sum()}/{len(items_df)}건 매칭")

            if model_code_col:
                model_code_map = dict(zip(so_items['_join_key'], so_items[model_code_col]))
                items_df['Model code'] = items_df['_join_key'].map(model_code_map)
                logger.debug(f"Model code 보강 완료: {items_df['Model code'].notna().sum()}/{len(items_df)}건 매칭")

            if OS_NAME_COLUMN in so_items.columns:
                os_name_map = dict(zip(so_items['_join_key'], so_items[OS_NAME_COLUMN]))
                items_df[OS_NAME_COLUMN] = items_df['_join_key'].map(os_name_map)
                logger.debug(
                    f"OS name 보강 완료: {items_df[OS_NAME_COLUMN].notna().sum()}/{len(items_df)}건 매칭"
                )

            items_df.drop(columns='_join_key', inplace=True)

        except Exception as e:
            logger.warning(f"Model number 보강 실패: {e}")

        return items_df

    @staticmethod
    def _attach_hs_codes(
        items_df: pd.DataFrame,
        customer_name: str,
    ) -> tuple[pd.DataFrame | None, list[str], str]:
        """선적서류(CI·PL·COO)에 실을 라인별 HS를 정한다 — 세 문서가 같은 판단을 쓴다

        자기네 수입통관 코드를 요구한 거래처(`HS_LINE_CUSTOMERS`)는 **그 코드로 한 장만**,
        나머지는 우리 수출신고 코드(`DEFAULT_HS_CODE`)다. 예전엔 SECTORIEL CI·PL을
        수출신고용 + 고객 제출용(`CI-HS_*`) 두 장으로 냈는데 고객 코드판 하나로 줄였다
        (2026-11-06 사용자 지시). 세 문서가 한 곳에서 정해야 같은 봉투의 CI·PL·COO가
        서로 다른 코드를 주장하지 않는다.

        Returns:
            (`_hs_code` 열이 붙은 사본, 경고 목록, 오류 메시지).
            오류 메시지가 있으면 사본은 None이고 **문서를 만들지 않는다**
        """
        if not is_hs_line_customer(customer_name):
            enriched, _ = enrich_hs_codes(items_df, default_code=DEFAULT_HS_CODE)
            return enriched, [], ''

        # OS name이 통째로 없으면 전 행이 조용히 미지정으로 떨어진다 — 한 줄 미지정과
        # 컬럼 자체 부재는 다른 사건이다. 빈 HS 열 문서를 성공으로 내보내지 않는다.
        # 수출신고 기본값으로 메우지도 않는다 — 고객이 받기로 한 코드가 아니다.
        if OS_NAME_COLUMN not in items_df.columns:
            return None, [], (
                f"SO 조인 실패로 '{OS_NAME_COLUMN}'가 없어 고객 HS 코드를 정할 수 없습니다"
            )

        enriched, unmatched = enrich_hs_codes(items_df)
        warnings = [
            f"HS 코드 미지정 {len(unmatched)}줄 (추측하지 않고 비워 둠 — 고객 확인 필요): "
            + ', '.join(unmatched)
        ] if unmatched else []
        return enriched, warnings, ''

    def _enrich_with_weight(self, items_df: pd.DataFrame) -> pd.DataFrame:
        """PO_해외 Model+옵션 기반으로 Net Weight (Weight per unit) 보강

        DN 아이템을 (SO_ID, Line item) 복합키로 PO_해외와 조인하여,
        PO 라인의 Model + Y옵션을 Weight 시트와 매칭한 단위중량을
        'Weight per unit' 컬럼에 채웁니다.
        """
        so_id_col = resolve_column(items_df.columns, 'so_id')
        line_col = 'Line item' if 'Line item' in items_df.columns else None
        if not so_id_col or not line_col:
            logger.debug("SO_ID/Line item 컬럼 없음 — Weight 보강 건너뜀")
            return items_df

        line_weight_map = build_po_line_weight_map()
        if not line_weight_map:
            return items_df

        items_df = items_df.copy()
        weights = [
            line_weight_map.get(
                (str(row[so_id_col]).strip(), normalize_line_item(row[line_col]))
            )
            for _, row in items_df.iterrows()
        ]
        items_df['Weight per unit'] = weights
        matched = sum(w is not None for w in weights)
        logger.debug(f"Weight 보강 완료: {matched}/{len(items_df)}건 매칭")
        return items_df


    def generate_po(
        self,
        order_no: str,
        force: bool = False,
        skip_history: bool = False,
    ) -> DocumentResult:
        """Purchase Order 생성

        Args:
            order_no: RCK Order No. (예: ND-0001)
            force: 중복 발주 및 검증 오류 무시
            skip_history: 이력 저장 건너뛰기

        Returns:
            DocumentResult
        """
        logger.info(f"PO 생성 시작: {order_no}")

        # 1. 중복 발주 체크
        if not force:
            dup_info = check_duplicate_order(order_no)
            if dup_info:
                return DocumentResult.duplicate_result(
                    order_no=order_no,
                    previous_date=dup_info['생성일시'],
                    previous_file=Path(dup_info['생성파일']).name,
                )

        # 2. 데이터 검색
        order_data = self._finder.find_po(order_no)
        if order_data is None:
            return DocumentResult.not_found_result(order_no)

        # 3. 데이터 검증
        if order_data.is_multi_item:
            validation = validate_multiple_items(order_data.items_df)
        else:
            validation = validate_order_data(order_data.first_item)

        if validation.has_errors and not force:
            return DocumentResult.validation_error_result(
                order_no=order_no,
                errors=validation.errors,
                warnings=validation.warnings,
            )

        # 4. 출력 디렉토리 생성
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        # 5. 파일명 생성
        customer_name = order_data.get_value('customer_name', 'Unknown')
        output_file = generate_output_filename("PO", order_no, customer_name, OUTPUT_DIR)

        if not validate_output_path(output_file, OUTPUT_DIR):
            return DocumentResult.file_error_result(
                order_no=order_no,
                error_message="출력 경로 검증 실패",
            )

        # 6. 문서 생성
        try:
            wb = create_po_workbook(order_data.first_item, order_data.items_df)
            wb.save(output_file)
            logger.info(f"PO 생성 완료: {output_file}")

        except PermissionError:
            return DocumentResult.file_error_result(
                order_no=order_no,
                error_message=f"파일이 열려있거나 권한 없음: {output_file.name}",
            )
        except Exception as e:
            logger.exception("PO 생성 중 오류 발생")
            # 롤백: 부분 생성된 파일 삭제
            if output_file.exists():
                try:
                    output_file.unlink()
                except (IOError, OSError, PermissionError):
                    pass
            return DocumentResult.file_error_result(
                order_no=order_no,
                error_message=str(e),
            )

        # 7. 이력 저장
        history_ok = True
        if not skip_history:
            history_ok = save_to_history(output_file, order_no, customer_name)
            if not history_ok:
                logger.warning("이력 저장 실패 - 발주서는 정상 생성됨")

        result = DocumentResult.success_result(
            output_file=output_file,
            order_no=order_no,
            customer_name=customer_name,
            item_count=order_data.item_count,
            warnings=validation.warnings,
        )
        if not history_ok:
            result.history_saved = False
            result.warnings.append("이력 저장 실패 — 발주서는 정상 생성되었으나 po_history에 기록되지 않았습니다.")
        return result

    def generate_ts(
        self,
        doc_id: str,
        doc_type: str = 'DN',
    ) -> DocumentResult:
        """거래명세표 생성

        Args:
            doc_id: DN_ID 또는 선수금_ID
            doc_type: 'DN' 또는 'ADV'

        Returns:
            DocumentResult
        """
        logger.info(f"거래명세표 생성 시작: {doc_id} (유형: {doc_type})")

        # 템플릿 확인
        if not TS_TEMPLATE_FILE.exists():
            return DocumentResult.file_error_result(
                order_no=doc_id,
                error_message=f"템플릿 파일 없음: {TS_TEMPLATE_FILE}",
            )

        # 데이터 검색
        if doc_type == 'ADV':
            result = self._finder.find_so_for_advance(doc_id)
            if result is None:
                return DocumentResult.not_found_result(doc_id)
            _, order_data = result
        else:  # DN
            order_data = self._finder.find_dn(doc_id)
            if order_data is None:
                return DocumentResult.not_found_result(doc_id)

        # 출력 디렉토리 생성
        TS_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        # 파일명 생성
        customer_name = order_data.get_value('customer_name', 'Unknown')
        prefix = "TS_ADV" if doc_type == 'ADV' else "TS"
        output_file = generate_output_filename(prefix, doc_id, customer_name, TS_OUTPUT_DIR)

        if not validate_output_path(output_file, TS_OUTPUT_DIR):
            return DocumentResult.file_error_result(
                order_no=doc_id,
                error_message="출력 경로 검증 실패",
            )

        # 문서 생성
        try:
            create_ts_xlwings(
                template_path=TS_TEMPLATE_FILE,
                output_path=output_file,
                order_data=order_data.first_item,
                items_df=order_data.items_df,
                doc_type=doc_type,
            )
            logger.info(f"거래명세표 생성 완료: {output_file}")

        except FileNotFoundError as e:
            return DocumentResult.file_error_result(
                order_no=doc_id,
                error_message=str(e),
            )
        except PermissionError:
            return DocumentResult.file_error_result(
                order_no=doc_id,
                error_message=f"파일이 열려있거나 권한 없음: {output_file.name}",
            )
        except Exception as e:
            logger.exception("거래명세표 생성 중 오류 발생")
            return DocumentResult.file_error_result(
                order_no=doc_id,
                error_message=str(e),
            )

        return DocumentResult.success_result(
            output_file=output_file,
            order_no=doc_id,
            customer_name=customer_name,
            item_count=order_data.item_count,
        )

    def generate_pi(self, so_id: str) -> DocumentResult:
        """Proforma Invoice 생성

        Args:
            so_id: SO_ID (예: SOO-2026-0001)

        Returns:
            DocumentResult
        """
        logger.info(f"PI 생성 시작: {so_id}")

        # 템플릿 확인
        if not PI_TEMPLATE_FILE.exists():
            return DocumentResult.file_error_result(
                order_no=so_id,
                error_message=f"템플릿 파일 없음: {PI_TEMPLATE_FILE}",
            )

        # 데이터 검색
        order_data = self._finder.find_so_export(so_id)
        if order_data is None:
            return DocumentResult.not_found_result(so_id)

        # 출력 디렉토리 생성
        PI_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        # 파일명 생성
        customer_name = order_data.get_value('customer_name', 'Unknown')
        output_file = generate_output_filename("PI", so_id, customer_name, PI_OUTPUT_DIR)

        if not validate_output_path(output_file, PI_OUTPUT_DIR):
            return DocumentResult.file_error_result(
                order_no=so_id,
                error_message="출력 경로 검증 실패",
            )

        # 문서 생성
        try:
            create_pi_xlwings(
                template_path=PI_TEMPLATE_FILE,
                output_path=output_file,
                order_data=order_data.first_item,
                items_df=order_data.items_df,
            )
            logger.info(f"PI 생성 완료: {output_file}")

        except FileNotFoundError as e:
            return DocumentResult.file_error_result(
                order_no=so_id,
                error_message=str(e),
            )
        except PermissionError:
            return DocumentResult.file_error_result(
                order_no=so_id,
                error_message=f"파일이 열려있거나 권한 없음: {output_file.name}",
            )
        except Exception as e:
            logger.exception("PI 생성 중 오류 발생")
            return DocumentResult.file_error_result(
                order_no=so_id,
                error_message=str(e),
            )

        return DocumentResult.success_result(
            output_file=output_file,
            order_no=so_id,
            customer_name=customer_name,
            item_count=order_data.item_count,
        )

    def generate_ci(self, dn_id: str) -> DocumentResult:
        """Commercial Invoice 생성

        Args:
            dn_id: DN_ID (예: DNO-2026-0001)

        Returns:
            DocumentResult
        """
        logger.info(f"CI 생성 시작: {dn_id}")

        # 템플릿 확인
        if not CI_TEMPLATE_FILE.exists():
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=f"템플릿 파일 없음: {CI_TEMPLATE_FILE}",
            )

        # 데이터 검색 (DN_해외 + Customer_해외 JOIN)
        order_data = self._finder.find_dn_export(dn_id)
        if order_data is None:
            return DocumentResult.not_found_result(dn_id)

        # SO_해외에서 Model number 보강
        items_df = self._enrich_from_so_lines(order_data)
        customer_name = order_data.get_value('customer_name', 'Unknown')
        # 라인별 HS — 고객 코드를 받은 거래처는 그 코드, 나머지는 수출신고 기본값
        hs_items_df, warnings, hs_error = self._attach_hs_codes(items_df, customer_name)
        if hs_error:
            return DocumentResult.file_error_result(order_no=dn_id, error_message=hs_error)

        # 출력 디렉토리 생성
        CI_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        # 파일명 생성
        output_file = generate_output_filename("CI", dn_id, customer_name, CI_OUTPUT_DIR)

        if not validate_output_path(output_file, CI_OUTPUT_DIR):
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message="출력 경로 검증 실패",
            )

        # 문서 생성
        try:
            create_ci_xlwings(
                template_path=CI_TEMPLATE_FILE,
                output_path=output_file,
                order_data=hs_items_df.iloc[0],
                items_df=hs_items_df,
            )
            logger.info(f"CI 생성 완료: {output_file}")

        except FileNotFoundError as e:
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=str(e),
            )
        except PermissionError:
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=f"파일이 열려있거나 권한 없음: {output_file.name}",
            )
        except Exception as e:
            logger.exception("CI 생성 중 오류 발생")
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=str(e),
            )

        return DocumentResult.success_result(
            output_file=output_file,
            order_no=dn_id,
            customer_name=customer_name,
            item_count=order_data.item_count,
            warnings=warnings,
        )

    def generate_coo(self, dn_id: str) -> DocumentResult:
        """Certificate of Origin 생성 (xlsx + PDF)

        HS는 CI·PL과 같은 판단(`_attach_hs_codes`)이다 — 자기네 코드를 요구한 거래처
        (`HS_LINE_CUSTOMERS`)는 고객 코드, 나머지는 수출신고 기본값. 같이 제출되는 CI와
        코드가 맞아야 한다.

        PDF는 고객에게 보내는 본, xlsx는 손볼 원본이라 둘 다 남긴다. PDF 변환이 실패하면
        xlsx는 그대로 두고 `errors`로 알린다 — CLI는 실패로 집계한다(보낼 본이 없다).

        Args:
            dn_id: DN_ID (예: DNO-2026-0001)

        Returns:
            DocumentResult — `output_file`=xlsx, `extra_files`=[PDF]
        """
        logger.info(f"COO 생성 시작: {dn_id}")

        if not COO_TEMPLATE_FILE.exists():
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=f"템플릿 파일 없음: {COO_TEMPLATE_FILE}",
            )

        order_data = self._finder.find_dn_export(dn_id)
        if order_data is None:
            return DocumentResult.not_found_result(dn_id)

        items_df = self._enrich_from_so_lines(order_data)
        customer_name = order_data.get_value('customer_name', 'Unknown')

        coo_items_df, warnings, hs_error = self._attach_hs_codes(items_df, customer_name)
        if hs_error:
            return DocumentResult.file_error_result(order_no=dn_id, error_message=hs_error)

        COO_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        output_file = generate_output_filename("COO", dn_id, customer_name, COO_OUTPUT_DIR)

        if not validate_output_path(output_file, COO_OUTPUT_DIR):
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message="출력 경로 검증 실패",
            )

        try:
            create_coo_xlwings(
                template_path=COO_TEMPLATE_FILE,
                output_path=output_file,
                order_data=coo_items_df.iloc[0],
                items_df=coo_items_df,
            )
            logger.info(f"COO 생성 완료: {output_file}")

        except FileNotFoundError as e:
            return DocumentResult.file_error_result(order_no=dn_id, error_message=str(e))
        except PermissionError:
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=f"파일이 열려있거나 권한 없음: {output_file.name}",
            )
        except Exception as e:
            logger.exception("COO 생성 중 오류 발생")
            return DocumentResult.file_error_result(order_no=dn_id, error_message=str(e))

        extra_files: list[Path] = []
        errors: list[str] = []
        try:
            extra_files.append(export_pdf(output_file))
        except Exception as e:
            logger.exception("COO PDF 변환 실패")
            errors.append(f"PDF 변환 실패 (xlsx는 생성됨): {e}")

        result = DocumentResult.success_result(
            output_file=output_file,
            order_no=dn_id,
            customer_name=customer_name,
            item_count=order_data.item_count,
            warnings=warnings,
        )
        result.extra_files = extra_files
        result.errors = errors
        return result

    @staticmethod
    def _fi_order_label(key: str, items: pd.DataFrame, customer_po: str = '') -> str:
        """FI 파일명의 주문 라벨 — `{key}_{NO-XXXX}[_{Customer PO}]`

        NO-XXXX는 `DN_해외.RCK PO`(RCK → NOAH 발주번호)로, 문서에 실린 라인에서 모은다.
        발주번호별 분리 생성이면 하나, 발주번호(`--po`) 기준 통합이면 여럿일 수 있어
        `+`로 잇는다 (2026-09 실측: Customer PO 232건 중 1건이 NO 5개).
        RCK PO 컬럼이 없거나 전부 공란이면 NO를 붙이지 않는다.
        """
        parts = [key]
        rck_po_col = resolve_column(items.columns, 'rck_po')
        if rck_po_col:
            nos = items[rck_po_col].dropna().astype(str).str.strip()
            nos = sorted(set(nos[nos != '']))
            if nos:
                parts.append('+'.join(nos))
        if customer_po:
            parts.append(str(customer_po))
        return '_'.join(parts)

    @staticmethod
    def _numbered_lines_error(order_no: str, items: pd.DataFrame) -> DocumentResult | None:
        """INV 번호가 있는 라인은 DN 번호로 내지 않는다 — 있으면 거부 결과, 없으면 None

        같은 라인이 DN 번호와 INV 번호 두 가지로 나가면 업체는 서로 다른 청구 두 건으로
        본다. `create_fi.py`는 `invoices_of()`로 미리 갈라 `generate_fi_by_invoice()`를
        부르므로, 이 가드는 다른 호출부가 그 갈래를 건너뛸 때만 걸린다.
        """
        numbers = sorted(set(invoice_numbers(items)) - {''})
        if not numbers:
            return None
        return DocumentResult.validation_error_result(
            order_no=order_no,
            errors=[f"INV 번호가 있는 라인입니다 ({', '.join(numbers)}) — INV 번호로 생성하세요"],
        )

    def generate_fi(self, dn_id: str, rck_po: str | None = None) -> DocumentResult:
        """Final Invoice 생성 — INV 번호를 넣기 전 방식 (Invoice No = DN_ID)

        INV 번호가 있는 DN은 `generate_fi_by_invoice()`로 만든다.

        Args:
            dn_id: DN_ID (예: DNO-2026-0001)
            rck_po: RCK PO 번호 (지정 시 해당 발주 아이템만 포함)

        Returns:
            DocumentResult
        """
        label = f"{dn_id} / {rck_po}" if rck_po else dn_id
        logger.info(f"FI 생성 시작: {label}")

        # 템플릿 확인
        if not FI_TEMPLATE_FILE.exists():
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=f"템플릿 파일 없음: {FI_TEMPLATE_FILE}",
            )

        # 데이터 검색 (DN_해외 + Customer_해외 JOIN)
        order_data = self._finder.find_dn_export(dn_id)
        if order_data is None:
            return DocumentResult.not_found_result(dn_id)

        # RCK PO 필터링
        if rck_po is not None:
            items_df = order_data.all_items
            rck_po_col = resolve_column(items_df.columns, 'rck_po')
            if rck_po_col:
                filtered = items_df[items_df[rck_po_col] == rck_po]
                if filtered.empty:
                    return DocumentResult.not_found_result(
                        f"{dn_id} (RCK PO: {rck_po})"
                    )
                order_data = OrderData.from_result(filtered)
            else:
                logger.warning("RCK PO 컬럼을 찾을 수 없음 — 전체 아이템으로 생성")

        refused = self._numbered_lines_error(dn_id, order_data.all_items)
        if refused:
            return refused

        # 출력 디렉토리 생성
        FI_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        # 파일명 생성: FI_{DN_ID}_{NO-XXXX}_… — PO 분리 시엔 Customer PO까지 붙인다
        customer_name = order_data.get_value('customer_name', 'Unknown')
        customer_po = order_data.get_value('customer_po', '') if rck_po else ''
        order_label = self._fi_order_label(dn_id, order_data.all_items, customer_po)
        output_file = generate_output_filename("FI", order_label, customer_name, FI_OUTPUT_DIR)

        if not validate_output_path(output_file, FI_OUTPUT_DIR):
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message="출력 경로 검증 실패",
            )

        return self._create_fi(dn_id, order_data, output_file, customer_name)

    @staticmethod
    def _create_fi(
        order_no: str,
        order_data: OrderData,
        output_file: Path,
        customer_name: str,
        invoice_no: str | None = None,
    ) -> DocumentResult:
        """FI xlsx + PDF — INV 번호·DN·발주번호 세 경로가 공유한다

        Invoice Date는 실린 라인의 선적일(`resolve_invoice_date`), 헤더 번호(Invoice No·
        Customer PO·DN 번호)는 `build_fi_references`가 정하고, 두 판단의 경고(선적일
        공란·라인마다 다름, 여러 DN·여러 PO)는 `warnings`로 돌려준다.

        PDF는 고객에게 보내는 본, xlsx는 손볼 원본이라 둘 다 남긴다(COO와 같은 규약).
        PDF 변환이 실패하면 xlsx는 그대로 두고 `errors`로 알린다 — CLI는 실패로 집계한다.

        Args:
            invoice_no: INV 번호. None이면 예전 방식(Invoice No = 첫 라인의 DN_ID)

        Returns:
            DocumentResult — `output_file`=xlsx, `extra_files`=[PDF]
        """
        invoice_date, warnings = resolve_invoice_date(order_data.all_items)
        refs, ref_warnings = build_fi_references(order_data.all_items, invoice_no)
        warnings = warnings + ref_warnings

        try:
            create_fi_xlwings(
                template_path=FI_TEMPLATE_FILE,
                output_path=output_file,
                order_data=order_data.first_item,
                items_df=order_data.items_df,
                invoice_date=invoice_date,
                refs=refs,
            )
            logger.info(f"FI 생성 완료: {output_file}")

        except FileNotFoundError as e:
            return DocumentResult.file_error_result(
                order_no=order_no,
                error_message=str(e),
            )
        except PermissionError:
            return DocumentResult.file_error_result(
                order_no=order_no,
                error_message=f"파일이 열려있거나 권한 없음: {output_file.name}",
            )
        except Exception as e:
            logger.exception("FI 생성 중 오류 발생")
            return DocumentResult.file_error_result(
                order_no=order_no,
                error_message=str(e),
            )

        extra_files: list[Path] = []
        errors: list[str] = []
        try:
            extra_files.append(export_pdf(output_file))
        except Exception as e:
            logger.exception("FI PDF 변환 실패")
            errors.append(f"PDF 변환 실패 (xlsx는 생성됨): {e}")

        result = DocumentResult.success_result(
            output_file=output_file,
            order_no=order_no,
            customer_name=customer_name,
            item_count=order_data.item_count,
            warnings=warnings,
        )
        result.extra_files = extra_files
        result.errors = errors
        return result

    def generate_fi_by_invoice(self, invoice_no: str) -> DocumentResult:
        """INV 번호 기준 Final Invoice 생성 — 그 번호가 적힌 `DN_해외` 행 전부가 한 장

        DN·발주번호를 가리지 않는다: 번호를 어떻게 묶어 넣었는지가 곧 인보이스 단위다
        (`fi_invoice`). 거래처나 통화가 섞였으면 만들지 않는다.

        Args:
            invoice_no: INV 번호 (예: INV-2026-0001)

        Returns:
            DocumentResult
        """
        logger.info(f"FI 생성 시작 (INV): {invoice_no}")

        if not FI_TEMPLATE_FILE.exists():
            return DocumentResult.file_error_result(
                order_no=invoice_no,
                error_message=f"템플릿 파일 없음: {FI_TEMPLATE_FILE}",
            )

        order_data = self._finder.find_dn_export_by_invoice(invoice_no)
        if order_data is None:
            return DocumentResult.not_found_result(invoice_no)

        items = order_data.all_items
        errors = check_invoice_lines(items)
        if errors:
            return DocumentResult.validation_error_result(order_no=invoice_no, errors=errors)

        # 입력 표기(소문자·공백)가 아니라 시트에 적힌 번호를 찍는다
        number = invoice_numbers(items).iloc[0]

        FI_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        # 파일명: FI_{INV}_{NO-XXXX}[_{Customer PO}]_… — Customer PO는 하나일 때만
        customer_name = order_data.get_value('customer_name', 'Unknown')
        customer_pos = unique_texts(items, 'customer_po')
        order_label = self._fi_order_label(
            number, items, customer_pos[0] if len(customer_pos) == 1 else '')
        output_file = generate_output_filename("FI", order_label, customer_name, FI_OUTPUT_DIR)

        if not validate_output_path(output_file, FI_OUTPUT_DIR):
            return DocumentResult.file_error_result(
                order_no=number,
                error_message="출력 경로 검증 실패",
            )

        return self._create_fi(number, order_data, output_file, customer_name, invoice_no=number)

    def generate_fi_by_customer_po(self, customer_po: str) -> DocumentResult:
        """Customer PO(발주번호) 기준 Final Invoice 생성 — INV 번호를 넣기 전 방식

        복수 DN에 걸친 동일 Customer PO 아이템을 통합하여 FI를 생성합니다.
        INV 번호가 있는 라인은 `generate_fi_by_invoice()`로 만든다.

        Args:
            customer_po: 고객 발주번호 (예: 26KPO00144)

        Returns:
            DocumentResult
        """
        logger.info(f"FI 생성 시작 (Customer PO): {customer_po}")

        # 템플릿 확인
        if not FI_TEMPLATE_FILE.exists():
            return DocumentResult.file_error_result(
                order_no=customer_po,
                error_message=f"템플릿 파일 없음: {FI_TEMPLATE_FILE}",
            )

        # Customer PO로 데이터 검색 (복수 DN 통합)
        order_data = self._finder.find_dn_export_by_customer_po(customer_po)
        if order_data is None:
            return DocumentResult.not_found_result(customer_po)

        refused = self._numbered_lines_error(customer_po, order_data.all_items)
        if refused:
            return refused

        # 복수 DN 통합 시 Invoice No는 대표(첫) DN만 표기됨(헤더가 first_item 기준).
        # 청구 라인이 여러 DN에 걸치면 송장번호와 실제 청구물품이 불일치할 수 있어 경고.
        if order_data.items_df is not None and 'DN_ID' in order_data.items_df.columns:
            _dn_ids = sorted(
                order_data.items_df['DN_ID'].dropna().astype(str).str.strip().unique()
            )
            if len(_dn_ids) > 1:
                logger.warning(
                    "Customer PO %s가 복수 DN(%s)에 걸침 — Invoice No는 대표 DN만 표기됨, "
                    "송장 검토 필요", customer_po, ', '.join(_dn_ids),
                )

        # 출력 디렉토리 생성
        FI_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        # 파일명 생성: FI_{Customer PO}_{NO-XXXX}_… (복수 DN 통합이라 NO가 여럿일 수 있다)
        customer_name = order_data.get_value('customer_name', 'Unknown')
        order_label = self._fi_order_label(customer_po, order_data.all_items)
        output_file = generate_output_filename("FI", order_label, customer_name, FI_OUTPUT_DIR)

        if not validate_output_path(output_file, FI_OUTPUT_DIR):
            return DocumentResult.file_error_result(
                order_no=customer_po,
                error_message="출력 경로 검증 실패",
            )

        return self._create_fi(customer_po, order_data, output_file, customer_name)

    def generate_pl(self, dn_id: str) -> DocumentResult:
        """Packing List 생성

        Args:
            dn_id: DN_ID (예: DNO-2026-0001)

        Returns:
            DocumentResult
        """
        logger.info(f"PL 생성 시작: {dn_id}")

        if not PL_TEMPLATE_FILE.exists():
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=f"템플릿 파일 없음: {PL_TEMPLATE_FILE}",
            )

        # 데이터 검색 (DN_해외 + Customer_해외 JOIN)
        order_data = self._finder.find_dn_export(dn_id)
        if order_data is None:
            return DocumentResult.not_found_result(dn_id)

        # SO_해외에서 Model number/Model code 보강
        items_df = self._enrich_from_so_lines(order_data)
        items_df = self._enrich_with_weight(items_df)
        customer_name = order_data.get_value('customer_name', 'Unknown')
        # CI와 같은 판단 — 고객 코드를 받은 거래처는 그 코드, 나머지는 수출신고 기본값
        hs_items_df, warnings, hs_error = self._attach_hs_codes(items_df, customer_name)
        if hs_error:
            return DocumentResult.file_error_result(order_no=dn_id, error_message=hs_error)

        PL_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        output_file = generate_output_filename("PL", dn_id, customer_name, PL_OUTPUT_DIR)

        if not validate_output_path(output_file, PL_OUTPUT_DIR):
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message="출력 경로 검증 실패",
            )

        try:
            create_pl_xlwings(
                template_path=PL_TEMPLATE_FILE,
                output_path=output_file,
                order_data=hs_items_df.iloc[0],
                items_df=hs_items_df,
            )
            logger.info(f"PL 생성 완료: {output_file}")

        except FileNotFoundError as e:
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=str(e),
            )
        except PermissionError:
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=f"파일이 열려있거나 권한 없음: {output_file.name}",
            )
        except Exception as e:
            logger.exception("PL 생성 중 오류 발생")
            return DocumentResult.file_error_result(
                order_no=dn_id,
                error_message=str(e),
            )

        return DocumentResult.success_result(
            output_file=output_file,
            order_no=dn_id,
            customer_name=customer_name,
            item_count=order_data.item_count,
            warnings=warnings,
        )

    def generate_oc(self, so_id: str) -> DocumentResult:
        """Order Confirmation 생성

        Args:
            so_id: SO_ID (예: SOO-2026-0001)

        Returns:
            DocumentResult
        """
        logger.info(f"OC 생성 시작: {so_id}")

        if not OC_TEMPLATE_FILE.exists():
            return DocumentResult.file_error_result(
                order_no=so_id,
                error_message=f"템플릿 파일 없음: {OC_TEMPLATE_FILE}",
            )

        # 데이터 검색 (SO_해외 + Customer_해외 JOIN)
        order_data = self._finder.find_so_export_with_customer(so_id)
        if order_data is None:
            return DocumentResult.not_found_result(so_id)

        OC_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        customer_name = order_data.get_value('customer_name', 'Unknown')
        output_file = generate_output_filename("OC", so_id, customer_name, OC_OUTPUT_DIR)

        if not validate_output_path(output_file, OC_OUTPUT_DIR):
            return DocumentResult.file_error_result(
                order_no=so_id,
                error_message="출력 경로 검증 실패",
            )

        try:
            create_oc_xlwings(
                template_path=OC_TEMPLATE_FILE,
                output_path=output_file,
                order_data=order_data.first_item,
                items_df=order_data.items_df,
            )
            logger.info(f"OC 생성 완료: {output_file}")

        except FileNotFoundError as e:
            return DocumentResult.file_error_result(
                order_no=so_id,
                error_message=str(e),
            )
        except PermissionError:
            return DocumentResult.file_error_result(
                order_no=so_id,
                error_message=f"파일이 열려있거나 권한 없음: {output_file.name}",
            )
        except Exception as e:
            logger.exception("OC 생성 중 오류 발생")
            return DocumentResult.file_error_result(
                order_no=so_id,
                error_message=str(e),
            )

        return DocumentResult.success_result(
            output_file=output_file,
            order_no=so_id,
            customer_name=customer_name,
            item_count=order_data.item_count,
        )
