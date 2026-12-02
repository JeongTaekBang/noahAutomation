"""대시보드 배포판 기동기 (dashboard_dist/_run_dashboard.py) — 데이터 파일 정하기

받는 사람 PC에서 일어나는 일을 대화상자만 바꿔 끼워 그대로 돌린다:

  - 지정해 둔 파일이 멀쩡하면 아무것도 묻지 않는다 (평소 실행)
  - 첫 실행: OneDrive에서 찾아 **가장 최근 것**을 보여 주고 [예] → ini 기록
  - 못 찾으면 공유 폴더 추가법 안내 → 파일 대화상자
  - 못 쓰는 파일을 고르면 사유를 보여 주고 다시 (세 번까지)
  - 취소하면 ini를 건드리지 않는다
  - 설정.bat(--setup)은 지금 폴더에서 대화상자를 연다

ini는 config.py의 실제 리더로 되읽어 본다 — 기동기가 쓴 형식을 config가 못 읽으면
첫 실행만 되고 다음 실행부터 매번 다시 묻는다.
"""

from __future__ import annotations

import importlib.util
import os
import sqlite3
import sys
import time
from pathlib import Path

import pytest

import noah_gui  # 프로젝트 루트를 sys.path에 올리기 위한 앵커 (test_noah_gui와 동일)
from po_generator import config, onedrive

PROJECT_ROOT = Path(noah_gui.__file__).resolve().parent
LAUNCHER_PATH = PROJECT_ROOT / "dashboard_dist" / "_run_dashboard.py"


@pytest.fixture
def launcher():
    """테스트마다 새로 로드 — monkeypatch가 다른 테스트로 새지 않게"""
    spec = importlib.util.spec_from_file_location("_run_dashboard_probe", LAUNCHER_PATH)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def make_db(path: Path, *, synced: bool = True, age_days: float = 0) -> Path:
    """sync_db가 만든 것처럼 생긴 DB (`_sync_meta` 테이블)"""
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(path)
    table = "_sync_meta" if synced else "something_else"
    conn.execute(f"CREATE TABLE {table} (table_name TEXT PRIMARY KEY, last_sync TEXT)")
    conn.commit()
    conn.close()
    if age_days:
        stamp = time.time() - age_days * 86400
        os.utime(path, (stamp, stamp))
    return path


class FakeUI:
    """대화상자 대역 — 정해 둔 답만 돌려준다. 예상 밖의 대화상자는 IndexError로 드러난다"""

    def __init__(self, answers=(), picks=()):
        self.answers = list(answers)
        self.picks = list(picks)
        self.messages: list[str] = []
        self.alerts: list[str] = []
        self.dialog_dirs: list[Path | None] = []

    def message(self, text, flags=0):
        self.messages.append(text)
        return self.answers.pop(0)

    def alert(self, text):
        self.alerts.append(text)

    def open_file_dialog(self, initial_dir):
        self.dialog_dirs.append(initial_dir)
        return self.picks.pop(0)


@pytest.fixture
def env(tmp_path, launcher, monkeypatch):
    """가짜 OneDrive + 앱 폴더 — 대화상자는 FakeUI로"""

    class Env:
        root = tmp_path / "OneDrive - Rotork plc"
        app = tmp_path / "NOAH_Dashboard"
        ini = app / "noah_config.ini"
        # ini가 없을 때 config.py가 내리는 결론: 앱 폴더의 부모 — 그런 파일은 없다
        default_db = tmp_path / "noah_data.db"

        def use(self, ui: FakeUI) -> FakeUI:
            monkeypatch.setattr(launcher, "message", ui.message)
            monkeypatch.setattr(launcher, "alert", ui.alert)
            monkeypatch.setattr(launcher, "open_file_dialog", ui.open_file_dialog)
            return ui

        def resolve(self, current=None, **kw):
            return launcher.resolve_db(current or self.default_db, ini_file=self.ini, **kw)

        def ini_folder(self) -> str | None:
            """config.py의 실제 리더로 되읽은 data_folder"""
            monkeypatch.setattr(config, "_INI_FILE", self.ini)
            return config._read_ini().get("data_folder")

    e = Env()
    e.root.mkdir()
    e.app.mkdir()
    monkeypatch.setattr(onedrive, "onedrive_roots", lambda home=None: [e.root])
    return e


# === 데이터 파일 판정 =======================================================

class TestDbProblem:
    def test_synced_db_is_usable(self, tmp_path, launcher):
        assert launcher.db_problem(make_db(tmp_path / "noah_data.db")) is None

    def test_empty_file_is_rejected(self, tmp_path, launcher):
        """sqlite3.connect는 없는 경로에 0바이트 파일을 만든다 — 그걸 데이터로 잡으면 안 된다"""
        empty = tmp_path / "noah_data.db"
        empty.write_bytes(b"")
        assert "SQLite" in launcher.db_problem(empty)

    def test_other_file_type_is_rejected(self, tmp_path, launcher):
        fake = tmp_path / "noah_data.db"
        fake.write_text("엑셀 아님 DB 아님", encoding="utf-8")
        assert launcher.db_problem(fake) is not None

    def test_db_never_synced_is_rejected(self, tmp_path, launcher):
        db = make_db(tmp_path / "noah_data.db", synced=False)
        assert "동기화 기록" in launcher.db_problem(db)

    def test_other_name_is_rejected(self, tmp_path, launcher):
        """config는 '폴더/noah_data.db'를 연다 — 다른 이름의 사본을 고르면 그 옆 파일이 열린다"""
        db = make_db(tmp_path / "noah_data_backup.db")
        assert "noah_data.db" in launcher.db_problem(db)

    def test_missing_file(self, tmp_path, launcher):
        assert "없습니다" in launcher.db_problem(tmp_path / "noah_data.db")

    def test_probe_leaves_no_sidecar_files(self, tmp_path, launcher):
        """OneDrive 폴더에 -wal/-shm/-journal을 만들면 동기화가 그것까지 실어 나른다"""
        db = make_db(tmp_path / "noah_data.db")
        conn = sqlite3.connect(db)
        conn.execute("PRAGMA journal_mode=wal")
        conn.close()
        before = sorted(p.name for p in tmp_path.iterdir())

        assert launcher.db_problem(db) is None
        assert sorted(p.name for p in tmp_path.iterdir()) == before


def test_candidates_are_usable_and_newest_first(env, launcher):
    stale = make_db(env.root / "문서" / "백업" / "noah_data.db", age_days=60)
    real = make_db(env.root / "바탕 화면" / "업무" / "NOAH ACTUATION" / "noah_data.db")
    junk = env.root / "NOAH ACTUATION" / "noah_data.db"  # 얕지만 0바이트
    junk.parent.mkdir(parents=True)
    junk.write_bytes(b"")

    assert launcher.find_candidates() == [real, stale]


# === 평소 실행 ==============================================================

def test_configured_db_opens_without_asking(env, launcher, monkeypatch):
    db = make_db(env.root / "NOAH ACTUATION" / "noah_data.db")
    env.ini.write_text("[paths]\ndata_folder = 그대로\n", encoding="utf-8")
    env.use(FakeUI())  # 대화상자가 하나라도 뜨면 IndexError
    monkeypatch.setattr(launcher, "find_candidates", lambda: pytest.fail("탐색하면 안 된다"))

    assert env.resolve(db) == db
    assert env.ini.read_text(encoding="utf-8") == "[paths]\ndata_folder = 그대로\n"


# === 첫 실행 — 찾았을 때 ====================================================

def test_first_run_found_yes_records_folder(env, launcher):
    db = make_db(env.root / "NOAH ACTUATION" / "noah_data.db")
    ui = env.use(FakeUI(answers=[launcher.IDYES]))

    assert env.resolve() == db
    assert env.ini_folder() == str(db.parent)
    assert str(db) in ui.messages[0]
    assert "지정해 둔" not in ui.messages[0]  # 첫 실행이지 '다시 찾음'이 아니다


def test_first_run_shows_newest_copy_first(env, launcher):
    stale = make_db(env.root / "NOAH ACTUATION" / "noah_data.db", age_days=30)  # 얕은 쪽이 낡았다
    real = make_db(env.root / "바탕 화면" / "업무" / "NOAH ACTUATION" / "noah_data.db")
    ui = env.use(FakeUI(answers=[launcher.IDYES]))

    assert env.resolve() == real
    text = ui.messages[0]
    assert text.index(str(real)) < text.index(str(stale))
    assert "1개 더" in text


def test_no_opens_dialog_where_it_was_found(env, launcher):
    found = make_db(env.root / "NOAH ACTUATION" / "noah_data.db")
    other = make_db(env.app.parent / "다른 곳" / "noah_data.db")
    ui = env.use(FakeUI(answers=[launcher.IDNO], picks=[other]))

    assert env.resolve() == other
    assert ui.dialog_dirs == [found.parent]
    assert env.ini_folder() == str(other.parent)


def test_cancel_writes_nothing(env, launcher):
    make_db(env.root / "NOAH ACTUATION" / "noah_data.db")
    env.use(FakeUI(answers=[launcher.IDCANCEL]))

    assert env.resolve() is None
    assert not env.ini.exists()


# === 첫 실행 — 못 찾았을 때 =================================================

def test_not_found_explains_share_and_opens_dialog(env, launcher):
    elsewhere = make_db(env.app.parent / "D 드라이브" / "noah_data.db")
    ui = env.use(FakeUI(answers=[launcher.IDOK], picks=[elsewhere]))

    assert env.resolve() == elsewhere
    assert "[내 파일에 바로가기 추가]" in ui.messages[0]
    assert ui.dialog_dirs == [env.root]  # 단서가 없으면 OneDrive 루트에서
    assert env.ini_folder() == str(elsewhere.parent)


def test_not_found_cancel(env, launcher):
    ui = env.use(FakeUI(answers=[launcher.IDCANCEL]))

    assert env.resolve() is None
    assert ui.dialog_dirs == []
    assert not env.ini.exists()


# === 고른 파일 검사 =========================================================

def test_bad_pick_explains_and_retries(env, launcher):
    bad = env.app.parent / "엉뚱한 폴더" / "noah_data.db"
    bad.parent.mkdir()
    bad.write_bytes(b"")
    good = make_db(env.app.parent / "맞는 폴더" / "noah_data.db")
    ui = env.use(FakeUI(answers=[launcher.IDOK], picks=[bad, good]))

    assert env.resolve() == good
    assert len(ui.alerts) == 1 and "SQLite" in ui.alerts[0]
    assert ui.dialog_dirs[1] == bad.parent  # 다시 열 때는 방금 그 폴더에서


def test_gives_up_after_three_bad_picks(env, launcher):
    bad = env.app.parent / "noah_data.db"
    bad.write_bytes(b"")
    ui = env.use(FakeUI(answers=[launcher.IDOK], picks=[bad] * launcher.MAX_PICK_TRIES))

    assert env.resolve() is None
    assert len(ui.alerts) == launcher.MAX_PICK_TRIES
    assert not env.ini.exists()


def test_dialog_cancel(env, launcher):
    env.use(FakeUI(answers=[launcher.IDOK], picks=[None]))

    assert env.resolve() is None
    assert not env.ini.exists()


# === 공유 폴더가 옮겨졌을 때 / 설정.bat =====================================

def test_stale_ini_searches_again_and_says_why(env, launcher):
    env.ini.write_text(f"[paths]\ndata_folder = {env.root / '옛 폴더'}\n", encoding="utf-8")
    moved = make_db(env.root / "NOAH ACTUATION (새)" / "noah_data.db")
    ui = env.use(FakeUI(answers=[launcher.IDYES]))

    assert env.resolve(env.root / "옛 폴더" / "noah_data.db") == moved
    assert ui.messages[0].startswith("지정해 둔 데이터 파일을 쓸 수 없어")
    assert env.ini_folder() == str(moved.parent)


def test_setup_opens_dialog_in_current_folder(env, launcher, monkeypatch):
    current = make_db(env.root / "NOAH ACTUATION" / "noah_data.db")
    env.ini.write_text(f"[paths]\ndata_folder = {current.parent}\n", encoding="utf-8")
    before = env.ini.read_text(encoding="utf-8")
    ui = env.use(FakeUI(picks=[None]))
    monkeypatch.setattr(launcher, "find_candidates", lambda: pytest.fail("지금 파일이 단서다"))

    assert env.resolve(current, change=True) is None
    assert ui.dialog_dirs == [current.parent]
    assert ui.messages == []  # 찾았다는 확인 창 없이 바로 대화상자
    assert env.ini.read_text(encoding="utf-8") == before  # 취소 = 그대로


def test_setup_switches_file(env):
    current = make_db(env.root / "NOAH ACTUATION" / "noah_data.db")
    other = make_db(env.root / "다른 공유" / "noah_data.db")
    env.use(FakeUI(picks=[other]))

    assert env.resolve(current, change=True) == other
    assert env.ini_folder() == str(other.parent)


def test_setup_without_current_starts_near_found_copy(env):
    found = make_db(env.root / "NOAH ACTUATION" / "noah_data.db")
    ui = env.use(FakeUI(picks=[found]))

    assert env.resolve(change=True) == found
    assert ui.dialog_dirs == [found.parent]


# === main ===================================================================

@pytest.fixture
def clean_sys_path(monkeypatch):
    """main()은 앱 폴더를 sys.path 맨 앞에 넣는다 — 테스트 프로세스에 남지 않게"""
    monkeypatch.setattr(sys, "path", list(sys.path))


def test_main_starts_only_after_a_file_is_chosen(launcher, monkeypatch, clean_sys_path):
    started = []
    monkeypatch.setattr(launcher, "start_dashboard", lambda: started.append(1) or 0)

    monkeypatch.setattr(launcher, "resolve_db", lambda current, change=False: None)
    assert launcher.main([]) == 1
    assert started == []

    monkeypatch.setattr(launcher, "resolve_db", lambda current, change=False: Path("x.db"))
    assert launcher.main([]) == 0
    assert started == [1]


def test_main_setup_saves_without_starting(launcher, monkeypatch, clean_sys_path):
    calls = {}

    def fake_resolve(current, change=False):
        calls["change"] = change
        return Path("C:/공유/noah_data.db")

    monkeypatch.setattr(launcher, "resolve_db", fake_resolve)
    monkeypatch.setattr(launcher, "start_dashboard", lambda: pytest.fail("설정은 열지 않는다"))
    shown = []
    monkeypatch.setattr(launcher, "message", lambda text, flags=0: shown.append(text) or 1)

    assert launcher.main(["--setup"]) == 0
    assert calls["change"] is True
    assert len(shown) == 1 and "noah_data.db" in shown[0]


def test_file_dialog_does_not_prefill_the_name():
    """파일 이름 칸을 `File=`로 미리 채우지 않는다 — pywin32 311에서 실행마다 다르게 찼다

    같은 호출로 'noah_data' / 빈칸 / 'k you.'(메모리 잔여물)가 번갈아 나왔다 (2026-11-30 실측).
    동료 화면의 파일 이름 칸에 엉뚱한 글자가 찍힌다.
    """
    import ast

    tree = ast.parse(LAUNCHER_PATH.read_text(encoding="utf-8"))
    calls = [n for n in ast.walk(tree) if isinstance(n, ast.Call)
             and getattr(n.func, "attr", None) == "GetOpenFileNameW"]
    assert len(calls) == 1, "파일 대화상자 호출을 못 찾았습니다 (테스트가 낡았을 수 있음)"
    assert "File" not in {k.arg for k in calls[0].keywords}


def test_ini_written_where_config_reads_it(launcher):
    """기동기의 기본 ini 위치 = config.py가 읽는 위치 (배포판에서는 둘 다 앱 폴더)"""
    assert launcher.INI_FILE.name == config._INI_FILE.name
    assert launcher.INI_FILE.parent == launcher.APP_DIR
    assert config._INI_FILE.resolve().parent == Path(config.__file__).resolve().parent.parent

