"""OneDrive 파일 탐색 (po_generator/onedrive.py) — 문서생성기와 대시보드 배포판이 같이 쓴다

동료 PC에서 공유 폴더는 [내 파일에 바로가기 추가]로 OneDrive 루트 바로 아래에 붙고,
담당자 PC에서는 `바탕 화면\\업무\\NOAH ACTUATION` 깊이 3에 있다. 둘 다 찾혀야 하고,
얕은 쪽(공유받은 폴더)이 먼저 나와야 한다.
"""

from __future__ import annotations

from pathlib import Path

import noah_gui
from po_generator import onedrive


def _touch(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(b"x")
    return path


def test_roots_are_onedrive_folders_under_home(tmp_path):
    for name in ("OneDrive - Rotork plc", "OneDrive", "Documents"):
        (tmp_path / name).mkdir()
    (tmp_path / "onedrive_note.txt").write_text("file, not a root", encoding="utf-8")

    assert onedrive.onedrive_roots(tmp_path) == [tmp_path / "OneDrive",
                                                 tmp_path / "OneDrive - Rotork plc"]


def test_missing_home_gives_no_roots(tmp_path):
    assert onedrive.onedrive_roots(tmp_path / "없음") == []


def test_shared_folder_comes_before_deep_copy(tmp_path):
    """공유받은 폴더(깊이 1)가 담당자 폴더 구조(깊이 3)보다 먼저 — 이름은 대소문자 무시"""
    root = tmp_path / "OneDrive - Rotork plc"
    deep = _touch(root / "바탕 화면" / "업무" / "NOAH ACTUATION" / "noah_data.db")
    shared = _touch(root / "NOAH ACTUATION" / "NOAH_DATA.DB")

    found = onedrive.find_files("noah_data.db", timeout=10, max_depth=5, roots=[root])

    assert found == [shared, deep]


def test_depth_limit(tmp_path):
    root = tmp_path / "OneDrive"
    _touch(root / "a" / "b" / "c" / "noah_data.db")  # 깊이 3 폴더 안

    assert onedrive.find_files("noah_data.db", timeout=10, max_depth=2, roots=[root]) == []
    assert len(onedrive.find_files("noah_data.db", timeout=10, max_depth=3, roots=[root])) == 1


def test_limit_stops_early(tmp_path):
    root = tmp_path / "OneDrive"
    for i in range(3):
        _touch(root / f"f{i}" / "noah_data.db")

    assert len(onedrive.find_files("noah_data.db", timeout=10, max_depth=5, limit=1,
                                   roots=[root])) == 1


def test_folder_with_same_name_is_not_a_file(tmp_path):
    root = tmp_path / "OneDrive"
    (root / "noah_data.db").mkdir(parents=True)

    assert onedrive.find_files("noah_data.db", timeout=10, max_depth=5, roots=[root]) == []


def test_timeout_returns_what_was_found(tmp_path):
    """시간이 다하면 멈춘다 — 회사 PC의 큰 OneDrive 트리에서 분 단위로 멈추지 않게"""
    root = tmp_path / "OneDrive"
    _touch(root / "noah_data.db")

    assert onedrive.find_files("noah_data.db", timeout=-1, max_depth=5, roots=[root]) == []


def test_default_roots_come_from_home(tmp_path, monkeypatch):
    shared = _touch(tmp_path / "OneDrive - Rotork plc" / "NOAH ACTUATION" / "noah_data.db")
    monkeypatch.setattr(Path, "home", lambda: tmp_path)

    assert onedrive.find_files("noah_data.db", timeout=10, max_depth=5) == [shared]


def test_document_generator_uses_the_same_search(tmp_path, monkeypatch):
    """noah_gui(문서생성기)도 이 탐색을 쓴다 — 규칙이 갈리면 한쪽에서만 찾아진다"""
    root = tmp_path / "OneDrive - Rotork plc"
    data = _touch(root / "NOAH ACTUATION" / noah_gui.DATA_FILE_NAME)
    _touch(root / "NOAH ACTUATION" / "noah_data.db")  # 다른 이름은 안 잡힌다
    monkeypatch.setattr(onedrive, "onedrive_roots", lambda home=None: [root])

    assert noah_gui.find_data_files() == [data]
