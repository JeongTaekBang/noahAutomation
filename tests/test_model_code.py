"""SO_해외 모델 번호 열 = `Model code` (2026-11-17에 `Model number`에서 이름이 바뀌었다)

코드가 옛 이름만 찾아서, SO_해외를 읽는 문서가 **모델 번호 없이 조용히** 만들어졌다 —
11/16 OC는 `980774 SA05 SCP Set …`였는데 11/20부터 `ACTEA BUSH …`처럼 품목명만 찍혔다.
문서는 멀쩡히 만들어지니 열흘 넘게 아무도 몰랐다. 이 파일이 지키는 것:

- `'model'` 별칭이 새 이름도 찾고, PO 시트의 `Model`은 여전히 먼저 잡힌다
- OC 품목명 = 모델 번호 + 품목명, CLI 메뉴 5번 화면도 같은 줄
- DN 문서(CI·PL·COO)의 SO 보강 → 정렬·Item No.·HS 모델번호 판정까지 새 이름으로
- `AX Project number`가 모델 번호 자리에 끼어들지 않는다
- 열이 아예 없으면 경고, 생성기에 열 이름을 다시 박지 않는다
"""

from __future__ import annotations

import importlib
import inspect
import logging
from types import SimpleNamespace

import pandas as pd
import pytest

import create_oc
from po_generator import coo_generator as coo
from po_generator import utils
from po_generator.hs_code import HS_BOARDS, HS_COLUMN, OS_NAME_COLUMN, enrich_hs_codes
from po_generator.oc_generator import build_item_description
from po_generator.services.document_service import DocumentService
from po_generator.services.finder_service import FinderService, OrderData
from po_generator.utils import get_value, sort_by_model, to_text

SO = 'SOO-2026-0400'
DN = 'DNO-2026-0300'


class TestModelAlias:
    def test_새_이름을_찾는다(self):
        assert get_value(pd.Series({'Model code': '023069'}), 'model') == '023069'

    def test_옛_이름도_찾는다(self):
        """지난 파일(2026-11-17 전)을 다시 뽑아도 같은 문서가 나와야 한다"""
        assert get_value(pd.Series({'Model number': '023069'}), 'model') == '023069'

    def test_PO_시트의_Model이_먼저다(self):
        """발주서는 PO+SO 병합 행을 읽어 둘 다 있다 — 모델은 PO의 Model 그대로"""
        row = pd.Series({'Model': 'NA015', 'Model code': '66853010035'})
        assert get_value(row, 'model') == 'NA015'

    def test_PO_Model이_비어도_고객_품번으로_메우지_않는다(self):
        """빈 Model은 필수 필드 누락으로 잡혀야 한다 (validators.REQUIRED_FIELDS)"""
        row = pd.Series({'Model': None, 'Model code': '66853010035'})
        assert get_value(row, 'model', None) is None


class TestOcItemDescription:
    def test_모델_번호를_앞에_붙인다(self):
        item = pd.Series({'Model code': 'NSA09-220VAC', 'Item name': '90Nm - Electric Actuator-220VAC+ALS'})
        assert build_item_description(item) == 'NSA09-220VAC 90Nm - Electric Actuator-220VAC+ALS'

    def test_앞_0을_지킨다(self):
        """로더가 dtype=str로 읽는다 — '023069'가 23069가 되면 고객이 못 찾는다"""
        item = pd.Series({'Model code': '023069', 'Item name': 'SA09 90Nm 32s. 230V50HZ'})
        assert build_item_description(item) == '023069 SA09 90Nm 32s. 230V50HZ'

    def test_숫자로_읽혀도_소수점이_붙지_않는다(self):
        item = pd.Series({'Model code': 1000347471.0, 'Item name': 'MA002 400VAC 20RPM'})
        assert build_item_description(item) == '1000347471 MA002 400VAC 20RPM'

    @pytest.mark.parametrize('blank', [None, '', '  ', float('nan')])
    def test_모델_번호가_없으면_품목명만(self, blank):
        item = pd.Series({'Model code': blank, 'Item name': '190Nm - 24VDC Ex d + ALS'})
        assert build_item_description(item) == '190Nm - 24VDC Ex d + ALS'

    def test_품목명이_없으면_모델_번호만(self):
        assert build_item_description(pd.Series({'Model code': 'NLB3-A-M5-A-1-N', 'Item name': None})) == 'NLB3-A-M5-A-1-N'

    def test_AX_Project_number는_붙지_않는다(self):
        """SO_해외 행엔 AX Project number도 있다 — 'model_code' 별칭처럼 그리로 풀리면 안 된다"""
        item = pd.Series({'AX Project number': '82-15655.001', 'Item name': 'SR05 230VAC ALS FC SQ14'})
        assert build_item_description(item) == 'SR05 230VAC ALS FC SQ14'


def so_line(line: int, model: str | None, name: str, qty: int = 2, price: float = 100.0) -> dict:
    """SO_해외 한 행 (`load_so_export_with_customer` 출력 모양 — 실물처럼 AX Project number가 같이 있다)"""
    return {
        'SO_ID': SO, 'Customer name': 'PROVAL VALVE AUTOMATION PROJECTS CC', 'Line item': line,
        'AX Project number': '82-17601.001', 'Model code': model, 'Item name': name,
        'Item qty': qty, 'Sales Unit Price': price,
    }


def run_menu5(monkeypatch, result: pd.Series | pd.DataFrame) -> None:
    """메뉴 5번(`create_oc.py`)이 생성 전에 찍는 화면 — 문서 생성은 대역이 멈춘다"""
    order = OrderData.from_result(result)
    service = SimpleNamespace(
        finder=SimpleNamespace(find_so_export_with_customer=lambda so_id: order),
        generate_oc=lambda so_id: SimpleNamespace(success=False, status=None, errors=[], message='테스트 중단'),
    )
    monkeypatch.setattr(create_oc, 'DocumentService', lambda: service)
    create_oc.generate_oc(SO)


class TestMenu5Console:
    def test_다중_아이템_줄에_모델_번호가_보인다(self, monkeypatch, capsys):
        rows = pd.DataFrame([
            so_line(14, 'NSA09-220VAC', '90Nm - Electric Actuator-220VAC+ALS'),
            so_line(1, None, '190Nm - 24VDC Ex d + ALS', qty=1, price=2500.0),
        ])
        run_menu5(monkeypatch, rows)
        out = capsys.readouterr().out
        assert '1. NSA09-220VAC 90Nm - Electric Actuator-220VAC+ALS x 2 @ 100.00' in out
        assert '2. 190Nm - 24VDC Ex d + ALS x 1 @ 2,500.00' in out

    def test_단일_아이템도_모델_번호가_보인다(self, monkeypatch, capsys):
        run_menu5(monkeypatch, pd.Series(so_line(1, '58-89A015-1000', 'NA015 230VAC PCU 19SQ 45DEG')))
        assert '품목: 58-89A015-1000 NA015 230VAC PCU 19SQ 45DEG' in capsys.readouterr().out


# === DN 문서 (CI·PL·COO) — DN에는 모델 번호가 없어 SO_해외에서 붙인다 ===========

def so_export(model_col: str | None = 'Model code') -> pd.DataFrame:
    """SO_해외 — L1 스페어(모델번호로만 HS가 정해진다), L2 액추에이터, L3 운임"""
    rows = [
        {'SO_ID': SO, 'Line item': 1, 'Model': '980748', OS_NAME_COLUMN: 'Electric Spares'},
        {'SO_ID': SO, 'Line item': 2, 'Model': '023130', OS_NAME_COLUMN: 'Noah NA'},
        {'SO_ID': SO, 'Line item': 3, 'Model': None, OS_NAME_COLUMN: 'Noah NA'},
    ]
    df = pd.DataFrame(rows)
    df['AX Project number'] = '82-17601.001'
    if model_col is None:
        return df.drop(columns='Model')
    return df.rename(columns={'Model': model_col})


def dn_items() -> pd.DataFrame:
    """DN_해외 행 — 품목명 'PIECE DETACHEE'는 어느 품목명 규칙에도 안 걸린다"""
    return pd.DataFrame([
        {'DN_ID': DN, 'SO_ID': SO, 'Line item': 3, 'Item': 'FEDEX COST', 'Qty': 1, 'Customer PO': 'PO-1'},
        {'DN_ID': DN, 'SO_ID': SO, 'Line item': 2, 'Item': 'NA15 150Nm 20s. 230V50HZ', 'Qty': 2, 'Customer PO': 'PO-1'},
        {'DN_ID': DN, 'SO_ID': SO, 'Line item': 1, 'Item': 'PIECE DETACHEE', 'Qty': 1, 'Customer PO': 'PO-1'},
    ])


def enriched(monkeypatch, so: pd.DataFrame) -> pd.DataFrame:
    """`DocumentService._enrich_from_so_lines` — CI·PL·COO가 생성기에 넘기기 전에 거치는 보강"""
    finder = FinderService()
    monkeypatch.setattr(finder, 'load_so_export_data', lambda: so)
    return DocumentService(finder=finder)._enrich_from_so_lines(OrderData.from_result(dn_items()))


def models_by_line(items: pd.DataFrame) -> dict[int, str]:
    return {int(row['Line item']): to_text(get_value(row, 'model', '')) for _, row in items.iterrows()}


class TestDnDocuments:
    @pytest.mark.parametrize('model_col', ['Model code', 'Model number'])
    def test_SO_보강이_모델_번호를_붙인다(self, monkeypatch, model_col):
        """새 이름과 지난 파일의 옛 이름 둘 다"""
        assert models_by_line(enriched(monkeypatch, so_export(model_col))) == {1: '980748', 2: '023130', 3: ''}

    def test_HS_모델번호_판정이_살아난다(self, monkeypatch):
        """SECTORIEL 스페어는 모델번호가 1순위 — 빠지면 미매칭(빈칸)으로 떨어진다"""
        items, unmatched = enrich_hs_codes(enriched(monkeypatch, so_export()))
        hs = dict(zip(items['Line item'], items[HS_COLUMN]))
        assert hs[1] == HS_BOARDS
        assert unmatched == []

    def test_CI_PL은_모델_번호_순이다(self, monkeypatch):
        """'023130' < '980748', 모델 번호 없는 운임 줄은 맨 뒤"""
        assert list(sort_by_model(enriched(monkeypatch, so_export()))['Line item']) == [2, 1, 3]

    def test_COO_Item_No가_모델_번호다(self, monkeypatch):
        items, _ = enrich_hs_codes(enriched(monkeypatch, so_export()))
        assert {line.line: line.item_no for line in coo.build_coo_lines(items)} == {'1': '980748', '2': '023130'}

    def test_모델_번호_열이_없으면_AX_Project_number로_메우지_않는다(self, monkeypatch):
        """예전 보강은 'model_code' 별칭이라 Model code가 빠지면 AX Project number로 풀렸다"""
        assert models_by_line(enriched(monkeypatch, so_export(model_col=None))) == {1: '', 2: '', 3: ''}

    def test_모델_번호_열이_없으면_원래_순서(self):
        df = pd.DataFrame({'Line item': [3, 1, 2], 'AX Project number': ['c', 'a', 'b']})
        assert list(sort_by_model(df)['Line item']) == [3, 1, 2]


class TestMissingColumnWarning:
    """열 이름이 또 바뀌면 첫 문서에서 알 수 있게 — 이번엔 열흘 넘게 조용했다"""

    @pytest.fixture
    def workbook(self, tmp_path, monkeypatch):
        def _make(so_columns: dict) -> None:
            path = tmp_path / 'NOAH_SO_PO_DN.xlsx'
            with pd.ExcelWriter(path) as writer:
                pd.DataFrame([{'SO_ID': SO, 'Line item': 1, **so_columns}]).to_excel(
                    writer, sheet_name=utils.SO_EXPORT_SHEET, index=False)
                pd.DataFrame([{'C-code by 해외': 'C-0999', 'Bill to 1': 'X'}]).to_excel(
                    writer, sheet_name=utils.CUSTOMER_EXPORT_SHEET, index=False)
            monkeypatch.setattr(utils, 'NOAH_SO_PO_DN_FILE', path)
        return _make

    @pytest.mark.parametrize('loader', ['load_so_export_data', 'load_so_export_with_customer'])
    def test_모델_번호_열이_없으면_경고한다(self, workbook, caplog, loader):
        workbook({'AX Project number': '82-17601.001', 'Item name': 'SR05'})
        with caplog.at_level(logging.WARNING, logger='po_generator.utils'):
            getattr(utils, loader)()
        assert '모델 번호 열이 없습니다' in caplog.text

    @pytest.mark.parametrize('loader', ['load_so_export_data', 'load_so_export_with_customer'])
    def test_Model_code가_있으면_조용하다(self, workbook, caplog, loader):
        workbook({'Model code': '023069', 'Item name': 'SA09'})
        with caplog.at_level(logging.WARNING, logger='po_generator.utils'):
            df = getattr(utils, loader)()
        assert '모델 번호 열' not in caplog.text
        assert df['Model code'].iloc[0] == '023069'   # 문자열 그대로 (앞 0 보존)


# SO_해외 모델 번호를 읽는 곳 — 열 이름을 직접 쓰면 이름이 바뀔 때 그곳만 조용히 빠진다
# (2026-11-17: CI·PL 정렬과 SO 보강이 'Model number'를 박아 두고 있었다)
MODEL_READERS = [
    'po_generator.oc_generator',
    'po_generator.pi_generator',
    'po_generator.ci_generator',
    'po_generator.pl_generator',
    'po_generator.coo_generator',
    'po_generator.hs_code',
    'po_generator.services.document_service',
]


@pytest.mark.parametrize('module_name', MODEL_READERS)
def test_모델_번호는_별칭으로만_읽는다(module_name):
    source = inspect.getsource(importlib.import_module(module_name))
    offending = [
        line.strip() for line in source.splitlines()
        if not line.strip().startswith('#')
        and any(f"{q}{name}{q}" in line for name in ('Model number', 'Model code') for q in ("'", '"'))
    ]
    assert not offending, (
        f"{module_name}: 모델 번호 열 이름을 직접 쓴다 — get_value/resolve_column(…, 'model')로 읽을 것: {offending}"
    )
