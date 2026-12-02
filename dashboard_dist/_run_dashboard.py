"""NOAH 대시보드 기동 — 데이터 파일 확인 → 빈 포트 → streamlit → 브라우저
=====================================================================

배포판의 바로가기(`NOAH 대시보드.vbs`)가 pythonw로 부른다. 콘솔이 없으니 사람에게 할 말은
MessageBoxW로, 파일 고르기는 Windows 기본 파일 대화상자(win32gui)로 한다 — 대시보드 배포판은
tkinter를 잘라냈다. 빌드가 이 파일을 그대로 `app/_run_dashboard.py`로 담는다.

데이터 파일(noah_data.db) 정하기 — 담당자가 OneDrive로 공유한 폴더에 있다:
  1. `noah_config.ini`가 가리키는 파일이 있으면 묻지 않고 연다 (평소 실행)
  2. 없으면(첫 실행, 공유 폴더를 옮김) OneDrive를 뒤져 **가장 최근에 갱신된 것**을 보여 주고
     [예] 한 번으로 확정 → ini에 기록. [아니오]면 파일 대화상자.
     최근 순인 이유: 낡은 사본(백업 폴더 등)은 갱신이 멈춰 있다 — 문서생성기의 데이터 파일
     탐색에서 첫 번째 것을 그냥 썼다가 낡은 사본이 잡힌 적이 있다(setup_data_path.py 참조)
  3. 못 찾으면 공유 폴더를 내 OneDrive에 추가하는 법을 알려 주고 파일 대화상자

Usage:
    pythonw _run_dashboard.py            # 대시보드 열기
    pythonw _run_dashboard.py --setup    # 데이터 파일 다시 지정 (설정.bat)

모듈 최상위는 상수·함수 정의만 둔다 — 개발 PC의 테스트가 경로로 로드해 함수를 부른다.
"""
from __future__ import annotations

import argparse
import configparser
import ctypes
import datetime as dt
import sqlite3
import subprocess
import sys
import time
import urllib.error
import urllib.request
import webbrowser
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
PYTHONW = APP_DIR / "python" / "pythonw.exe"
# config.py가 읽는 곳과 같아야 한다 (po_generator/config.py: _INI_FILE = 앱 폴더)
INI_FILE = APP_DIR / "noah_config.ini"

TITLE = "NOAH 대시보드"
# config.DB_FILE = data_folder / 이 이름 — 다른 이름의 파일을 고르면 그 폴더의 이 이름을 연다
DB_NAME = "noah_data.db"
# sync_db.py가 매번 갱신하는 테이블 — 사이드바 '데이터 기준'이 여기서 나온다.
# 이게 없으면 이름만 같은 다른 파일이거나 동기화가 한 번도 안 된 DB다
REQUIRED_TABLE = "_sync_meta"

# 탐색은 첫 실행(또는 ini가 낡았을 때)에만 돈다. 트리를 다 훑으면 시간 전에 끝나므로
# 한도는 '최악의 경우 얼마나 기다리게 할까'다 (담당자 PC 전체 탐색 1~3초 실측).
SEARCH_TIMEOUT_SEC = 10.0
SEARCH_MAX_DEPTH = 5
MAX_PICK_TRIES = 3
SHOW_OTHER_COPIES = 3

# MessageBoxW
MB_OK, MB_OKCANCEL, MB_YESNOCANCEL = 0x0, 0x1, 0x3
MB_ICONERROR, MB_ICONQUESTION, MB_ICONWARNING, MB_ICONINFORMATION = 0x10, 0x20, 0x30, 0x40
# 콘솔도 창도 없는 프로세스라 그냥 띄우면 다른 창 뒤에 숨는다
MB_TOPMOST_FG = 0x40000 | 0x10000  # MB_TOPMOST | MB_SETFOREGROUND
IDOK, IDCANCEL, IDYES, IDNO = 1, 2, 6, 7

# 메시지 상자는 폭이 좁아(실측 ~350px) 긴 줄이 단어 중간에서 접힌다 — 줄을 짧게 끊어 둔다
HOW_TO_ADD_SHARE = (
    "공유받은 폴더를 내 OneDrive에 추가해 주세요.\n"
    "  1) 공유 메일의 링크로 폴더를 엽니다\n"
    "      (또는 OneDrive 웹 → [공유됨])\n"
    "  2) [내 파일에 바로가기 추가]를 누릅니다\n"
    "  3) 동기화가 끝나면 다시 실행하세요\n"
    "      — 자동으로 찾습니다"
)


# === 사람에게 묻기 (Windows 기본 대화상자) ==================================

def message(text: str, flags: int = MB_OK | MB_ICONINFORMATION) -> int:
    """MessageBoxW — 누른 버튼(IDOK/IDYES/…)을 돌려준다"""
    return int(ctypes.windll.user32.MessageBoxW(0, text, TITLE, flags | MB_TOPMOST_FG))


def alert(text: str) -> None:
    message(text, MB_OK | MB_ICONERROR)


def open_file_dialog(initial_dir: Path | None) -> Path | None:
    """파일 열기 대화상자 — 필터로 noah_data.db만 보인다. 취소하면 None

    파일 이름 칸을 미리 채우지 않는다(`File=`): pywin32 311에서 이름만 넘기면 칸이 실행마다
    다르게 찼다 — 'noah_data' / 빈칸 / 엉뚱한 글자('k you.', 메모리 잔여물) (2026-11-30 실측).
    """
    import pywintypes
    import win32con
    import win32gui

    try:
        name, _filter, _flags = win32gui.GetOpenFileNameW(
            InitialDir=str(initial_dir) if initial_dir else None,
            Filter=f"NOAH 데이터 ({DB_NAME})\0{DB_NAME}\0",
            Title=f"{DB_NAME} 파일을 고르세요 (담당자가 공유한 폴더 안에 있습니다)",
            Flags=(win32con.OFN_EXPLORER | win32con.OFN_FILEMUSTEXIST
                   | win32con.OFN_PATHMUSTEXIST | win32con.OFN_HIDEREADONLY
                   | win32con.OFN_NOCHANGEDIR),
        )
    except pywintypes.error as e:
        if e.winerror == 0:  # 사용자가 취소 (CommDlgExtendedError == 0)
            return None
        raise
    return Path(name)


# === 데이터 파일 판정 / 탐색 ================================================

def db_problem(path: Path) -> str | None:
    """대시보드가 읽을 수 있는 NOAH DB면 None, 아니면 사람이 읽을 사유

    잠금 없이 읽기만 한다(`immutable=1`) — OneDrive 폴더의 DB를 잠그면 동기화가 파일을
    교체하지 못해 '충돌된 사본'이 생긴다(dashboard.py: _db_snapshot 참조).
    """
    if path.name.lower() != DB_NAME:
        return f"파일 이름이 {DB_NAME} 이어야 합니다: {path.name}"
    if not path.is_file():
        return f"파일이 없습니다: {path}"
    try:
        with path.open("rb") as f:
            header = f.read(16)
    except OSError as e:
        return f"파일을 읽지 못했습니다 ({e.__class__.__name__}): {path}"
    if header != b"SQLite format 3\x00":
        return f"NOAH 데이터 파일이 아닙니다 (SQLite DB가 아님): {path}"
    try:
        conn = sqlite3.connect(path.absolute().as_uri() + "?mode=ro&immutable=1", uri=True)
        try:
            row = conn.execute("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?",
                               (REQUIRED_TABLE,)).fetchone()
        finally:
            conn.close()
    except sqlite3.Error as e:
        return f"DB를 열지 못했습니다 ({e}): {path}"
    if row is None:
        return f"NOAH 데이터 파일이 아닙니다 (동기화 기록 없음): {path}"
    return None


def find_candidates() -> list[Path]:
    """OneDrive에서 찾은 쓸 수 있는 noah_data.db — 최근 갱신 순 (쓰고 있는 파일이 앞에 온다)"""
    from po_generator.onedrive import find_files

    found = find_files(DB_NAME, timeout=SEARCH_TIMEOUT_SEC, max_depth=SEARCH_MAX_DEPTH)
    valid = [p for p in found if db_problem(p) is None]
    return sorted(valid, key=lambda p: p.stat().st_mtime, reverse=True)


def default_dir() -> Path:
    """파일 대화상자를 열 곳 — 아무 단서도 없을 때 (OneDrive 루트, 없으면 사용자 폴더)"""
    from po_generator.onedrive import onedrive_roots

    roots = onedrive_roots()
    return roots[0] if roots else Path.home()


def _modified(path: Path) -> str:
    try:
        return dt.datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
    except OSError:
        return "?"


# === 고르기 =================================================================

def pick_db(initial_dir: Path | None) -> Path | None:
    """파일 대화상자로 고르게 한다 — 못 쓰는 파일이면 사유를 보여 주고 다시

    세 번 틀리면 그만둔다 (끝나지 않는 대화상자는 닫을 방법이 없다).
    """
    for _ in range(MAX_PICK_TRIES):
        chosen = open_file_dialog(initial_dir)
        if chosen is None:
            return None
        reason = db_problem(chosen)
        if reason is None:
            return chosen
        alert(f"이 파일은 쓸 수 없습니다.\n\n{reason}")
        initial_dir = chosen.parent
    return None


def choose_found(candidates: list[Path], note: str = "") -> Path | None:
    """탐색 결과를 보여 주고 확정받는다 — [예] 1번 / [아니오] 파일 대화상자 / [취소] 그만

    note: 왜 다시 묻는지 (지정해 둔 파일을 못 쓰게 됐을 때) — 대화상자 맨 위에 붙는다
    """
    if not candidates:
        answer = message(
            f"{note}OneDrive에서 데이터 파일({DB_NAME})을 찾지 못했습니다.\n\n"
            f"{HOW_TO_ADD_SHARE}\n\n"
            "파일 위치를 알면 [확인]을 눌러 직접 고르세요.",
            MB_OKCANCEL | MB_ICONWARNING,
        )
        return pick_db(default_dir()) if answer == IDOK else None

    first, others = candidates[0], candidates[1:]
    text = f"{note}데이터 파일을 찾았습니다.\n\n{first}\n(마지막 갱신 {_modified(first)})"
    if others:
        listed = "\n".join(f"  {p}  ({_modified(p)})" for p in others[:SHOW_OTHER_COPIES])
        more = f"\n  … 외 {len(others) - SHOW_OTHER_COPIES}개" if len(others) > SHOW_OTHER_COPIES else ""
        text += f"\n\n같은 이름의 파일이 {len(others)}개 더 있습니다 (갱신이 더 오래됨):\n{listed}{more}"
    text += "\n\n[예]  이 파일로 대시보드 열기\n[아니오]  다른 파일 고르기"

    answer = message(text, MB_YESNOCANCEL | MB_ICONQUESTION)
    if answer == IDYES:
        return first
    if answer == IDNO:
        return pick_db(first.parent)
    return None


def write_ini(data_folder: Path, ini_file: Path = INI_FILE) -> None:
    """데이터 폴더를 ini에 기록 — config.py가 `[paths] data_folder`를 읽는다"""
    parser = configparser.ConfigParser(interpolation=None)
    parser["paths"] = {"data_folder": str(data_folder)}
    with ini_file.open("w", encoding="utf-8") as f:
        f.write("# NOAH 대시보드 설정 — 설치 폴더의 [설정.bat]으로 바꾸는 것을 권장합니다.\n")
        parser.write(f)


def resolve_db(current: Path, *, change: bool = False, ini_file: Path = INI_FILE) -> Path | None:
    """대시보드가 읽을 데이터 파일을 정한다 (필요하면 ini 기록)

    Args:
        current: config.py가 지금 결론 내린 DB 경로 (ini가 없으면 앱 폴더 옆 — 없는 파일)
        change:  지금 파일이 멀쩡해도 다시 고른다 (설정.bat)

    Returns:
        읽을 파일. None이면 사람이 고르지 않은 것 — ini는 그대로 둔다.
    """
    problem = db_problem(current)
    if problem is None and not change:
        return current

    if change:
        if problem is None:
            start = current.parent
        else:
            found = find_candidates()
            start = found[0].parent if found else default_dir()
        chosen = pick_db(start)
    else:
        # ini가 있는데 못 쓰면 공유 폴더가 옮겨졌거나 이름이 바뀐 것 — 왜 다시 묻는지 알린다
        note = f"지정해 둔 데이터 파일을 쓸 수 없어 다시 찾았습니다.\n({problem})\n\n" \
            if ini_file.exists() else ""
        chosen = choose_found(find_candidates(), note)

    if chosen is None:
        return None
    write_ini(chosen.parent, ini_file)
    return chosen


# === 기동 ===================================================================

def free_port() -> int:
    """OS에게 빈 포트를 받아 즉시 반납 — streamlit이 그 번호로 다시 연다

    8501로 박지 않는다: 이미 쓰고 있으면 streamlit이 그냥 실패한다.
    """
    import socket

    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def start_dashboard() -> int:
    """streamlit을 띄우고 응답하면 브라우저를 연다 — 서버가 끝날 때까지 기다린다

    127.0.0.1에만 바인딩한다: 회사 PC는 관리자 권한이 없어 방화벽 인바운드 규칙을 못
    만든다(실측: Access is denied). 0.0.0.0에 열면 승인할 수 없는 방화벽 프롬프트만 뜨고
    외부 접속은 어차피 안 된다 — 내 PC 전용임을 분명히 한다.
    """
    port = free_port()
    proc = subprocess.Popen(
        [str(PYTHONW), "-m", "streamlit", "run", "dashboard.py",
         "--server.port", str(port),
         "--server.address", "127.0.0.1",
         "--server.headless", "true",
         "--browser.gatherUsageStats", "false"],
        cwd=str(APP_DIR),
    )

    url = f"http://127.0.0.1:{port}"
    for _ in range(120):  # 최대 60초
        if proc.poll() is not None:
            alert("대시보드를 시작하지 못했습니다.\n\n"
                  "설치 폴더의 [NOAH 대시보드.bat] 을 실행하면\n"
                  "검은 창에 오류 내용이 표시됩니다.")
            return 1
        try:
            with urllib.request.urlopen(f"{url}/_stcore/health", timeout=1):
                break
        except (urllib.error.URLError, OSError):
            time.sleep(0.5)
    else:
        proc.terminate()
        alert("대시보드가 60초 안에 응답하지 않았습니다.")
        return 1

    webbrowser.open(url)
    try:
        proc.wait()
    except KeyboardInterrupt:
        proc.terminate()
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="NOAH 대시보드 기동")
    parser.add_argument("--setup", action="store_true", help="데이터 파일 다시 지정 (설정.bat)")
    args = parser.parse_args(argv)

    sys.path.insert(0, str(APP_DIR))
    from po_generator.config import DB_FILE  # ini를 읽는 곳 — 우선순위는 config.py가 정한다

    db = resolve_db(Path(DB_FILE), change=args.setup)
    if args.setup:
        if db is not None:
            message(f"데이터 파일을 지정했습니다.\n\n{db}\n\n"
                    "다음에 대시보드를 열 때부터 이 파일을 읽습니다.\n"
                    "이미 열어 둔 대시보드가 있으면 브라우저 탭을 닫고\n"
                    "바탕화면의 [NOAH 대시보드] 아이콘으로 다시 여세요.")
        return 0
    if db is None:
        return 1
    return start_dashboard()


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:  # pythonw — 잡지 않으면 아무 말 없이 사라진다
        alert(f"대시보드를 여는 중 문제가 생겼습니다.\n\n{exc.__class__.__name__}: {exc}\n\n"
              "설치 폴더의 [NOAH 대시보드.bat] 을 실행하면 자세한 내용이 표시됩니다.")
        sys.exit(1)
