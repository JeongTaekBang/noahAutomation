"""
NOAH 문서 생성기 GUI
=====================

발주서/거래명세표/PI/FI/OC/CI/PL과 거래처 납기현황 회신표를 창 하나에서 만듭니다.
사내 배포판(포터블 폴더)의 진입점이며, 개발 PC에서도 그대로 실행됩니다.

설계
----
GUI는 문서를 직접 만들지 않고 기존 CLI(`create_*.py`, `delivery_status.py`)를
**자식 프로세스로 실행**하고 표준출력을 화면에 흘립니다. 덕분에

  - 생성 로직에 GUI 코드가 섞이지 않는다 (CLI와 완전히 같은 코드 경로)
  - Excel COM이 자식 프로세스에 격리된다 (COM 오류가 나도 창이 죽지 않음)

Usage:
    python noah_gui.py
"""

from __future__ import annotations

import configparser
import os
import re
import subprocess
import sys
import threading
import time
import zipfile
from collections import deque
from pathlib import Path
from queue import Empty, Queue
from xml.sax.saxutils import unescape

import tkinter as tk
from tkinter import filedialog, messagebox, ttk


APP_DIR = Path(__file__).resolve().parent
INI_FILE = APP_DIR / "noah_config.ini"

# 배포 빌드가 만드는 버전 파일 — 개발 PC에는 없다 (없으면 타이틀에 버전 생략)
BUILD_INFO_FILE = APP_DIR / "BUILD_INFO.txt"

DATA_FILE_NAME = "NOAH_SO_PO_DN.xlsx"

# 데이터 파일 검증용 — 이 시트들이 있어야 NOAH 데이터 파일로 인정
REQUIRED_SHEETS = ("SO_국내", "PO_국내", "DN_국내")

# OneDrive 자동 탐색 한도 (회사 PC의 OneDrive 트리는 크고 Files On-Demand까지 겹쳐 느리다)
SEARCH_TIMEOUT_SEC = 3.0
SEARCH_MAX_DEPTH = 5


# === 문서 종류 정의 =========================================================
# key      : 내부 식별자
# label    : 라디오 버튼 표시명
# script   : 실행할 CLI
# id_label : ID 입력란 라벨
# hint     : 입력 예시
# out_attr : config.py의 출력 폴더 상수명 ([출력 폴더 열기]에 사용)
# options  : 이 문서에서만 보이는 옵션 위젯 키
# multi    : 한 번에 여러 건을 넘길 수 있는지
# 모든 키는 모든 항목에 있어야 한다 (tests/test_noah_gui.py가 검사)
DOC_TYPES: tuple[dict[str, object], ...] = (
    {
        'key': 'po', 'label': '발주서 (PO)', 'script': 'create_po.py',
        'id_label': 'PO_ID', 'hint': '예: ND-0001, NO-0001',
        'out_attr': 'OUTPUT_DIR', 'options': ('force',), 'multi': True,
    },
    {
        'key': 'ts', 'label': '거래명세표 (TS)', 'script': 'create_ts.py',
        'id_label': 'DN_ID / 선수금_ID', 'hint': '예: DND-2026-0001, ADV_2026-0001',
        'out_attr': 'TS_OUTPUT_DIR', 'options': ('merge', 'one_mail', 'mail'),
        'multi': True,
    },
    {
        'key': 'pi', 'label': 'Proforma Invoice (PI)', 'script': 'create_pi.py',
        'id_label': 'SO_ID', 'hint': '예: SOO-2026-0001',
        'out_attr': 'PI_OUTPUT_DIR', 'options': (), 'multi': True,
    },
    {
        'key': 'fi', 'label': 'Final Invoice (FI)', 'script': 'create_fi.py',
        'id_label': 'INV 번호 / DN_ID', 'hint': '예: INV-2026-0001, DNO-2026-0001',
        'out_attr': 'FI_OUTPUT_DIR', 'options': ('fi_mode',), 'multi': True,
    },
    {
        'key': 'oc', 'label': 'Order Confirmation (OC)', 'script': 'create_oc.py',
        'id_label': 'SO_ID', 'hint': '예: SOO-2026-0001',
        'out_attr': 'OC_OUTPUT_DIR', 'options': ('mail',), 'multi': True,
    },
    {
        'key': 'ci', 'label': 'Commercial Invoice (CI)', 'script': 'create_ci.py',
        'id_label': 'DN_ID', 'hint': '예: DNO-2026-0001',
        'out_attr': 'CI_OUTPUT_DIR', 'options': (), 'multi': True,
    },
    {
        'key': 'pl', 'label': 'Packing List (PL)', 'script': 'create_pl.py',
        'id_label': 'DN_ID', 'hint': '예: DNO-2026-0001',
        'out_attr': 'PL_OUTPUT_DIR', 'options': (), 'multi': True,
    },
    {
        'key': 'coo', 'label': 'Certificate of Origin (COO)', 'script': 'create_coo.py',
        'id_label': 'DN_ID', 'hint': '예: DNO-2026-0001 (xlsx + PDF)',
        'out_attr': 'COO_OUTPUT_DIR', 'options': (), 'multi': True,
    },
    # 유일하게 문서 ID가 아니라 거래처로 조회한다. CLI가 거래처 하나만 받으므로 multi=False.
    {
        'key': 'ds', 'label': '납기현황 (미출고 회신)', 'script': 'delivery_status.py',
        'id_label': '사업자번호 / 거래처명', 'hint': '예: 615-81-88675, 엔이에스',
        'out_attr': 'DS_OUTPUT_DIR', 'options': ('ds_mode', 'ds_all', 'mail'),
        'multi': False,
    },
    # 문서를 만드는 게 아니라 **데이터 파일에 써 넣는** 유일한 항목이라 기본이 미리보기다
    # ([워크북에 실제로 추가]를 켜야 쓴다). 기간 코드 하나만 받으므로 multi=False.
    {
        'key': 'dn', 'label': 'DN 출고기록 (자동 입력)', 'script': 'create_dn.py',
        'id_label': '기간 코드', 'hint': '예: P08',
        'out_attr': 'DN_OUTPUT_DIR', 'options': ('dn_write',),
        'multi': False,
    },
)

DOC_BY_KEY: dict[str, dict[str, object]] = {d['key']: d for d in DOC_TYPES}  # type: ignore[index]

# 체크박스 옵션 — 배선이 전부 같고 라벨만 달라서 표로 만든다.
# 라디오 모드(fi_mode, ds_mode)는 기본값·콜백이 제각각이라 코드로 남긴다.
CHECKBOX_OPTIONS: dict[str, str] = {
    'force': "검증 오류 무시하고 생성 (--force)",
    'merge': "월합 — 여러 DN을 한 장으로 (--merge)",
    # merge는 '문서'를 합치고, one_mail은 문서는 그대로 두고 '메일'만 합친다 (CLI가 동시 지정을 막는다)
    'one_mail': "메일만 거래처별 한 통으로 묶기 (--one-mail)",
    'mail': "메일 초안 만들기 (--mail)",
    'ds_all': "출고완료 건까지 포함 (--all)",
    # 꺼져 있으면 --dry-run(미리보기만) — 마스터 워크북을 건드리는 유일한 기능이라 기본이 OFF다
    'dn_write': "워크북에 실제로 추가 (끄면 미리보기만)",
}


def missing_scripts() -> list[str]:
    """DOC_TYPES가 가리키는 CLI 중 이 폴더에 없는 것

    개발 레포에서는 파일명 실수를, 배포 폴더에서는 APP_FILES 누락을 잡는다.
    판정이 갈리면 안 되므로 배포 빌드 verify()와 tests/test_noah_gui.py가
    이 함수 하나를 같이 쓴다.
    """
    return [str(d['script']) for d in DOC_TYPES
            if not (APP_DIR / str(d['script'])).exists()]


def read_build_info(path: Path = BUILD_INFO_FILE) -> str | None:
    """BUILD_INFO.txt의 버전 (없으면 None — 개발 PC가 그렇다)

    계약: 기계가 읽는 건 `version:`으로 시작하는 줄 하나뿐이고, 나머지는
    문의 대응용 사람 몫이다 (빌드 쪽 write_build_info와 짝).
    """
    try:
        text = path.read_text(encoding='utf-8', errors='replace')
    except OSError:
        return None
    for line in text.splitlines():
        if line.startswith('version:'):
            version = line.partition(':')[2].strip()
            return version or None
    return None


# === 설정 파일 ==============================================================

def read_ini() -> dict[str, str]:
    """noah_config.ini의 [paths] 섹션 로드"""
    if not INI_FILE.exists():
        return {}
    # utf-8-sig — 메모장으로 편집하면 BOM이 붙어 섹션을 못 찾는다 (config.py와 동일)
    parser = configparser.ConfigParser(interpolation=None)
    try:
        parser.read(INI_FILE, encoding='utf-8-sig')
    except (configparser.Error, OSError):
        return {}
    if not parser.has_section('paths'):
        return {}
    return {k: v.strip() for k, v in parser.items('paths') if v.strip()}


# 만든 문서가 쌓이는 곳 — 각자 바탕화면의 이 폴더 (아래 write_ini 참조)
OUTPUT_FOLDER_NAME = "NOAH 문서"


def desktop_dir() -> Path:
    """바탕화면 폴더

    회사 PC는 바탕화면이 OneDrive로 리디렉션(KFM)돼 있어 `%USERPROFILE%\\Desktop`이
    실제 바탕화면이 아니다 — 셸에 물어 리디렉션을 따라간다 (배포판 바로가기와 같은 이유).
    """
    import ctypes

    csidl_desktopdirectory = 0x0010
    buf = ctypes.create_unicode_buffer(260)
    if ctypes.windll.shell32.SHGetFolderPathW(None, csidl_desktopdirectory, None, 0, buf) == 0 \
            and buf.value:
        return Path(buf.value)
    return Path.home() / "Desktop"


def default_output_dir() -> Path:
    """배포판의 출력 폴더 — 바탕화면\\NOAH 문서"""
    return desktop_dir() / OUTPUT_FOLDER_NAME


def write_ini(data_folder: Path) -> None:
    """데이터 폴더를 ini에 기록 — 출력(문서·발주 이력)은 각자 바탕화면\\NOAH 문서

    데이터 파일은 공유 폴더에서 **읽기만** 하고, 만든 문서는 각자 자기 공간에 쓴다.
    예전에는 출력도 공유 폴더(= 데이터 폴더)에 써서 발주 이력을 한곳에 모았는데
    (전사 중복 발주 감지), 2026-11-30 동료 PC에서 발주서는 써졌는데 `po_history`만
    Permission denied로 실패했다. 공유 폴더는 PC마다 쓰기 상태가 갈릴 수 있어, 읽기
    권한만 있으면 되게 바꿨다. 잃는 것도 없었다 — 개발 PC는 이력을 프로젝트 폴더에
    따로 쌓고 있어 '전사 중복 감지'는 처음부터 동작하지 않았다.
    """
    parser = configparser.ConfigParser(interpolation=None)
    parser['paths'] = {
        'data_folder': str(data_folder),
        'output_base_dir': str(default_output_dir()),
    }
    with INI_FILE.open('w', encoding='utf-8') as f:
        f.write("# NOAH 문서 생성기 설정 — GUI의 [변경] 버튼으로 수정하는 것을 권장합니다.\n")
        parser.write(f)


def _same_path(a: str, b: str) -> bool:
    return os.path.normcase(os.path.normpath(a)) == os.path.normcase(os.path.normpath(b))


def migrate_output_dir() -> Path | None:
    """예전 판의 ini(출력 = 데이터 폴더 = 공유 폴더)를 바탕화면 출력으로 옮긴다

    설치.bat이 업데이트 때 부른다 — 설치는 ini를 보존하므로(데이터 파일을 다시 묻지
    않으려고) 그냥 두면 예전 출력 경로가 계속 쓰인다. 예전 write_ini는 늘 출력을
    데이터 폴더와 같게 썼으므로, 같으면 예전 기본값이고 다르면 누가 따로 정한 것이다.

    Returns:
        옮겼으면 새 출력 폴더, 손댈 것이 없으면 None
    """
    values = read_ini()
    data_folder = values.get('data_folder')
    if not data_folder:
        return None  # 아직 데이터 파일을 안 정했다 — 첫 실행 마법사가 새 규칙으로 쓴다
    current = values.get('output_base_dir')
    if current and not _same_path(current, data_folder):
        return None  # 따로 정한 출력 (이미 옮긴 것 포함) — 건드리지 않는다
    write_ini(Path(data_folder))
    return default_output_dir()


def effective_data_file() -> Path | None:
    """실제로 사용될 데이터 파일 경로

    config.py를 패키지 임포트 없이 단독 로드해 얻는다. `po_generator`를 정식으로
    임포트하면 __init__.py가 pandas까지 끌고 오므로 GUI 시작이 느려진다.

    개발 PC에는 user_settings.py가 있어 ini보다 우선한다. 화면에 ini 값을 보여주면
    실제 생성에 쓰이는 경로와 달라질 수 있어, 항상 config.py의 결론을 따른다.
    """
    config_path = APP_DIR / "po_generator" / "config.py"
    if not config_path.exists():
        return None
    try:
        import importlib.util
        spec = importlib.util.spec_from_file_location("_noah_config_probe", config_path)
        if spec is None or spec.loader is None:
            return None
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return Path(module.NOAH_SO_PO_DN_FILE)
    except Exception:
        return None


def output_dir_for(doc_key: str) -> Path | None:
    """문서 종류별 출력 폴더 (config.py 기준)"""
    config_path = APP_DIR / "po_generator" / "config.py"
    attr = DOC_BY_KEY[doc_key]['out_attr']
    try:
        import importlib.util
        spec = importlib.util.spec_from_file_location("_noah_config_probe", config_path)
        if spec is None or spec.loader is None:
            return None
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return Path(getattr(module, attr))  # type: ignore[arg-type]
    except Exception:
        return None


# === 데이터 파일 탐색 / 검증 ================================================

def sheet_names(xlsx_path: Path) -> list[str]:
    """xlsx의 시트명 목록 (pandas/openpyxl 없이 zip에서 직접)

    검증에 수 초짜리 pandas 로딩을 물리지 않기 위해 workbook.xml만 읽는다.
    """
    try:
        with zipfile.ZipFile(xlsx_path) as zf:
            xml = zf.read("xl/workbook.xml").decode("utf-8", "replace")
    except (zipfile.BadZipFile, KeyError, OSError):
        return []
    raw = re.findall(r'<sheet[^>]*\bname="([^"]*)"', xml)
    return [unescape(n, {"&quot;": '"', "&apos;": "'"}) for n in raw]


def looks_like_data_file(xlsx_path: Path) -> bool:
    """NOAH 데이터 파일로 보이는지 (필수 시트 존재 여부)"""
    names = set(sheet_names(xlsx_path))
    return all(s in names for s in REQUIRED_SHEETS)


def data_file_locked(xlsx_path: Path) -> bool:
    """다른 프로그램이 파일을 잡고 있는지

    누군가 Excel로 열어두었거나 OneDrive가 동기화 중이면 pandas가
    PermissionError로 죽는다. 5초 기다렸다가 트레이스백을 보여주는 대신
    실행 전에 걸러 사람이 읽을 수 있는 안내를 준다.
    """
    try:
        with xlsx_path.open('rb'):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


LOCK_HINT = (
    "\n[안내] NOAH_SO_PO_DN.xlsx를 다른 프로그램이 사용 중입니다.\n"
    "       Excel에서 파일을 닫거나 OneDrive 동기화가 끝난 뒤 다시 시도하세요.\n"
)


def find_data_files(timeout: float = SEARCH_TIMEOUT_SEC, limit: int | None = None) -> list[Path]:
    """OneDrive 폴더에서 NOAH_SO_PO_DN.xlsx 탐색 — 찾은 순서(얕은 곳부터)대로

    시간·깊이 제한이 핵심이다. 회사 PC의 OneDrive 트리를 제한 없이 훑으면
    분 단위로 멈춘다. limit에 닿거나 시간이 다하면 그때까지 찾은 것을 준다.

    사본이 여럿일 수 있다 — 실측(2026-09-14)으로 `문서\`에 낡은 사본이 하나 더 있어
    첫 번째 것만 돌려주면 그쪽이 잡혔다. 고르는 건 호출부 몫이다.
    """
    deadline = time.monotonic() + timeout
    target = DATA_FILE_NAME.lower()
    found: list[Path] = []

    try:
        home = Path.home()
        roots = [d for d in home.iterdir()
                 if d.is_dir() and d.name.lower().startswith("onedrive")]
    except (PermissionError, OSError):
        return found

    queue: deque[tuple[Path, int]] = deque((r, 0) for r in roots)
    while queue:
        if time.monotonic() > deadline:
            break
        folder, depth = queue.popleft()
        try:
            for item in folder.iterdir():
                if item.name.lower() == target and item.is_file():
                    found.append(item)
                    if limit is not None and len(found) >= limit:
                        return found
                if depth < SEARCH_MAX_DEPTH and item.is_dir():
                    queue.append((item, depth + 1))
        except (PermissionError, OSError):
            continue
    return found


def find_data_file(timeout: float = SEARCH_TIMEOUT_SEC) -> Path | None:
    """첫 번째로 찾은 데이터 파일 (GUI 마법사용 — 대화상자에서 사람이 다시 확인한다)"""
    found = find_data_files(timeout, limit=1)
    return found[0] if found else None


# === 자식 프로세스 ==========================================================

def child_python() -> str:
    """자식 CLI를 실행할 파이썬

    GUI는 pythonw.exe(콘솔 없음)로 뜨지만, 자식은 python.exe로 돌린다.
    """
    exe = Path(sys.executable)
    if exe.name.lower() == "pythonw.exe":
        console = exe.with_name("python.exe")
        if console.exists():
            return str(console)
    return str(exe)


def child_env() -> dict[str, str]:
    """자식 프로세스 환경변수

    UNBUFFERED가 없으면 진행 로그가 끝날 때 한꺼번에 쏟아지고,
    인코딩을 지정하지 않으면 파이프로 넘어온 한글이 깨진다.
    """
    env = os.environ.copy()
    env['PYTHONUNBUFFERED'] = '1'
    env['PYTHONIOENCODING'] = 'utf-8'
    env['PYTHONUTF8'] = '1'
    return env


def list_mode_selected(doc_key: str, ids: list[str], options: dict[str, object]) -> bool:
    """입력 없이 실행되는 '목록 보기' 모드인가

    FI는 발주번호를 비웠을 때, 납기현황은 목록 모드를 골랐을 때 목록만 출력한다.
    """
    if doc_key == 'fi':
        return options.get('fi_mode') == 'po' and not ids
    if doc_key == 'ds':
        return options.get('ds_mode') == 'list'
    return False


def build_command(doc_key: str, ids: list[str], options: dict[str, object]) -> list[str]:
    """문서 종류 + 옵션 → CLI 명령"""
    script = str(DOC_BY_KEY[doc_key]['script'])
    cmd = [child_python(), script]

    if doc_key == 'ds' and options.get('ds_mode') == 'list':
        # 거래처 목록만 — 입력란도 다른 옵션도 쓰지 않는다 (유일한 조기 반환)
        cmd.append('--list')
        return cmd

    if doc_key == 'fi' and options.get('fi_mode') == 'po':
        # 발주번호 기준 (복수 DN 통합). ID가 비면 사용 가능한 발주번호 목록 표시
        cmd.append('--po')

    cmd.extend(ids)

    if doc_key == 'po' and options.get('force'):
        cmd.append('--force')

    if doc_key == 'ts' and options.get('merge'):
        cmd.append('--merge')

    if doc_key == 'ts' and options.get('one_mail'):
        cmd.append('--one-mail')

    if doc_key == 'ds' and options.get('ds_all'):
        cmd.append('--all')

    if doc_key == 'dn':
        # 자식은 비대화형이라 y/N을 물을 수 없다 — 의도를 인자로 못 박는다.
        # 체크를 안 켰으면 미리보기까지만(--dry-run) 하고 워크북은 건드리지 않는다.
        cmd.append('--yes' if options.get('dn_write') else '--dry-run')

    # 메일을 지원하는 문서 — 자식은 비대화형이라 프롬프트가 자동으로 꺼지지만,
    # 의도를 명령에 남긴다 (로그에 그대로 찍혀 무엇을 눌렀는지 남는다)
    if 'mail' in DOC_BY_KEY[doc_key]['options']:  # type: ignore[operator]
        cmd.append('--mail' if options.get('mail') else '--no-mail')

    return cmd


# === 데이터 파일 지정 창 ====================================================

class SetupDialog(tk.Toplevel):
    """데이터 파일(NOAH_SO_PO_DN.xlsx) 지정"""

    def __init__(self, master: tk.Misc, current: Path | None, first_run: bool):
        super().__init__(master)
        self.title("데이터 파일 지정")
        self.resizable(False, False)
        self.result: Path | None = None
        self._search_thread: threading.Thread | None = None

        pad = {'padx': 12, 'pady': 6}

        intro = (
            "NOAH_SO_PO_DN.xlsx 파일의 위치를 지정하세요.\n"
            "OneDrive로 동기화된 로컬 파일이어야 합니다 (웹 링크는 사용할 수 없습니다)."
        )
        ttk.Label(self, text=intro, justify='left').grid(
            row=0, column=0, columnspan=3, sticky='w', **pad)

        self.path_var = tk.StringVar(value=str(current) if current else "")
        entry = ttk.Entry(self, textvariable=self.path_var, width=72)
        entry.grid(row=1, column=0, columnspan=2, sticky='we', padx=(12, 6), pady=6)
        ttk.Button(self, text="파일 찾기...", command=self._browse).grid(
            row=1, column=2, sticky='we', padx=(0, 12), pady=6)

        self.status_var = tk.StringVar(value="")
        ttk.Label(self, textvariable=self.status_var, foreground='#555').grid(
            row=2, column=0, columnspan=3, sticky='w', padx=12)

        btns = ttk.Frame(self)
        btns.grid(row=3, column=0, columnspan=3, sticky='e', **pad)
        self.search_btn = ttk.Button(btns, text="자동으로 찾기", command=self._auto_search)
        self.search_btn.pack(side='left', padx=4)
        ttk.Button(btns, text="확인", command=self._confirm).pack(side='left', padx=4)
        ttk.Button(btns, text="취소", command=self.destroy).pack(side='left', padx=4)

        self.columnconfigure(0, weight=1)
        self.transient(master)
        self.grab_set()
        entry.focus_set()

        if first_run and not self.path_var.get():
            self.after(100, self._auto_search)

    def _browse(self) -> None:
        initial = self.path_var.get().strip()
        initial_dir = str(Path(initial).parent) if initial else str(Path.home())
        chosen = filedialog.askopenfilename(
            parent=self,
            title="NOAH_SO_PO_DN.xlsx 선택",
            initialdir=initial_dir,
            filetypes=[("Excel 파일", "*.xlsx"), ("모든 파일", "*.*")],
        )
        if chosen:
            self.path_var.set(chosen)
            self.status_var.set("")

    def _auto_search(self) -> None:
        if self._search_thread and self._search_thread.is_alive():
            return
        self.search_btn.state(['disabled'])
        self.status_var.set("OneDrive에서 찾는 중...")

        result: list[Path | None] = []

        def work() -> None:
            result.append(find_data_file())

        self._search_thread = threading.Thread(target=work, daemon=True)
        self._search_thread.start()
        self._poll_search(result)

    def _poll_search(self, result: list[Path | None]) -> None:
        if self._search_thread and self._search_thread.is_alive():
            self.after(100, lambda: self._poll_search(result))
            return
        self.search_btn.state(['!disabled'])
        found = result[0] if result else None
        if found:
            self.path_var.set(str(found))
            self.status_var.set("찾았습니다. 경로를 확인하고 [확인]을 누르세요.")
        else:
            self.status_var.set(
                "자동으로 찾지 못했습니다. [파일 찾기...]로 직접 지정하세요.")

    def _confirm(self) -> None:
        raw = self.path_var.get().strip().strip('"')
        if not raw:
            messagebox.showwarning("경로 없음", "파일 경로를 지정하세요.", parent=self)
            return

        # 공유 링크를 붙여넣는 경우가 가장 흔한 실수다. pandas는 URL을 읽지 못한다.
        if raw.lower().startswith(("http://", "https://")):
            messagebox.showerror(
                "웹 링크는 사용할 수 없습니다",
                "웹 링크(https://...)는 사용할 수 없습니다.\n\n"
                "OneDrive 웹에서 해당 파일을 열고 [내 파일에 바로가기 추가]를 누른 뒤,\n"
                "동기화가 끝나면 [파일 찾기...]로 내 PC의 파일을 선택하세요.",
                parent=self,
            )
            return

        path = Path(raw)
        if path.is_dir():
            path = path / DATA_FILE_NAME
        if not path.exists():
            messagebox.showerror(
                "파일 없음", f"파일을 찾을 수 없습니다:\n{path}", parent=self)
            return

        if not looks_like_data_file(path):
            found = ", ".join(sheet_names(path)[:8]) or "(시트를 읽지 못함)"
            proceed = messagebox.askyesno(
                "시트 확인 필요",
                f"필요한 시트({', '.join(REQUIRED_SHEETS)})를 찾지 못했습니다.\n\n"
                f"이 파일의 시트: {found}\n\n"
                "그래도 이 파일을 사용할까요?",
                parent=self,
            )
            if not proceed:
                return

        try:
            write_ini(path.parent)
        except OSError as e:
            messagebox.showerror("설정 저장 실패", f"{e}", parent=self)
            return

        self.result = path
        self.destroy()


# === 메인 창 ================================================================

class MainWindow(ttk.Frame):

    def __init__(self, master: tk.Tk):
        super().__init__(master, padding=10)
        self.master: tk.Tk = master
        self.grid(sticky='nsew')
        master.columnconfigure(0, weight=1)
        master.rowconfigure(0, weight=1)

        self.proc: subprocess.Popen[str] | None = None
        self.queue: Queue[tuple[str, object]] = Queue()
        self.option_vars: dict[str, tk.Variable] = {}
        self.saw_lock_error = False

        self._build_header()
        self._build_doc_types()
        self._build_input()
        self._build_log()

        self.columnconfigure(0, weight=1)
        self.rowconfigure(3, weight=1)

        self._on_doc_change()
        self._refresh_data_path()

    # --- 화면 구성 ---------------------------------------------------------

    def _build_header(self) -> None:
        frame = ttk.LabelFrame(self, text="데이터 파일", padding=8)
        frame.grid(row=0, column=0, sticky='we', pady=(0, 8))
        frame.columnconfigure(0, weight=1)

        self.data_path_var = tk.StringVar(value="")
        ttk.Label(frame, textvariable=self.data_path_var, foreground='#333').grid(
            row=0, column=0, sticky='w')
        ttk.Button(frame, text="변경...", command=self._change_data_file).grid(
            row=0, column=1, sticky='e', padx=(8, 0))

    def _build_doc_types(self) -> None:
        frame = ttk.LabelFrame(self, text="문서 종류", padding=8)
        frame.grid(row=1, column=0, sticky='we', pady=(0, 8))

        self.doc_var = tk.StringVar(value='po')
        for i, doc in enumerate(DOC_TYPES):
            ttk.Radiobutton(
                frame, text=str(doc['label']), value=str(doc['key']),
                variable=self.doc_var, command=self._on_doc_change,
            ).grid(row=i % 4, column=i // 4, sticky='w', padx=(0, 24), pady=2)

    def _build_input(self) -> None:
        frame = ttk.LabelFrame(self, text="입력", padding=8)
        frame.grid(row=2, column=0, sticky='we', pady=(0, 8))
        frame.columnconfigure(0, weight=1)

        self.id_label_var = tk.StringVar(value="")
        ttk.Label(frame, textvariable=self.id_label_var).grid(row=0, column=0, sticky='w')

        self.id_text = tk.Text(frame, height=5, width=60, font=('맑은 고딕', 10))
        self.id_text.grid(row=1, column=0, sticky='we', pady=(2, 6))

        self.options_frame = ttk.Frame(frame)
        self.options_frame.grid(row=2, column=0, sticky='w')

        btns = ttk.Frame(frame)
        btns.grid(row=3, column=0, sticky='e', pady=(6, 0))
        self.run_btn = ttk.Button(btns, text="생성", command=self._run)
        self.run_btn.pack(side='left', padx=4)
        self.stop_btn = ttk.Button(btns, text="중지", command=self._stop, state='disabled')
        self.stop_btn.pack(side='left', padx=4)
        ttk.Button(btns, text="출력 폴더 열기", command=self._open_output).pack(
            side='left', padx=4)

    def _build_log(self) -> None:
        frame = ttk.LabelFrame(self, text="진행 상황", padding=8)
        frame.grid(row=3, column=0, sticky='nsew')
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

        self.log = tk.Text(frame, height=14, width=90, font=('맑은 고딕', 9),
                           state='disabled', wrap='word', background='#fbfbfb')
        self.log.grid(row=0, column=0, sticky='nsew')
        scroll = ttk.Scrollbar(frame, orient='vertical', command=self.log.yview)
        scroll.grid(row=0, column=1, sticky='ns')
        self.log.configure(yscrollcommand=scroll.set)

        self.log.tag_configure('error', foreground='#c00000')
        self.log.tag_configure('warn', foreground='#b35c00')
        self.log.tag_configure('meta', foreground='#666')

    # --- 상태 갱신 ---------------------------------------------------------

    def _refresh_data_path(self) -> None:
        path = effective_data_file()
        if path and path.exists():
            self.data_path_var.set(str(path))
        elif path:
            self.data_path_var.set(f"{path}  ← 파일 없음")
        else:
            self.data_path_var.set("(지정되지 않음)")

    def _default_id_label(self, doc: dict[str, object]) -> str:
        """입력란 기본 라벨 — 여러 건을 못 받는 문서에는 줄바꿈 안내를 빼야 한다"""
        suffix = ', 여러 건은 줄바꿈' if doc['multi'] else ', 한 번에 한 곳'
        return f"{doc['id_label']}   ({doc['hint']}{suffix})"

    def _on_doc_change(self) -> None:
        doc = DOC_BY_KEY[self.doc_var.get()]
        self.id_label_var.set(self._default_id_label(doc))

        for child in self.options_frame.winfo_children():
            child.destroy()
        self.option_vars.clear()

        for opt in doc['options']:  # type: ignore[union-attr]
            if opt in CHECKBOX_OPTIONS:
                var = tk.BooleanVar(value=False)
                ttk.Checkbutton(self.options_frame, variable=var,
                                text=CHECKBOX_OPTIONS[opt]).pack(anchor='w')
                self.option_vars[opt] = var
            elif opt == 'fi_mode':
                var = tk.StringVar(value='dn')
                ttk.Radiobutton(self.options_frame, variable=var, value='dn',
                                text="INV 번호 / DN_ID 기준 — INV 번호는 그 한 장, DN_ID는 그 DN의 인보이스 전부",
                                command=self._on_fi_mode).pack(anchor='w')
                ttk.Radiobutton(
                    self.options_frame, variable=var, value='po',
                    text="발주번호 기준 — 비워두면 발주번호 목록 표시",
                    command=self._on_fi_mode).pack(anchor='w')
                self.option_vars['fi_mode'] = var
            elif opt == 'ds_mode':
                var = tk.StringVar(value='customer')
                ttk.Radiobutton(self.options_frame, variable=var, value='customer',
                                text="거래처 조회 — 사업자번호 또는 거래처명",
                                command=self._on_ds_mode).pack(anchor='w')
                ttk.Radiobutton(
                    self.options_frame, variable=var, value='list',
                    text="거래처 목록 — 미출고 잔량이 있는 거래처 (--list)",
                    command=self._on_ds_mode).pack(anchor='w')
                self.option_vars['ds_mode'] = var

    def _on_fi_mode(self) -> None:
        mode = self.option_vars.get('fi_mode')
        if mode is None:
            return
        if mode.get() == 'po':
            self.id_label_var.set("발주번호 (Customer PO)   (예: 26KPO00144, 여러 건은 줄바꿈)")
        else:
            self.id_label_var.set(self._default_id_label(DOC_BY_KEY['fi']))

    def _on_ds_mode(self) -> None:
        mode = self.option_vars.get('ds_mode')
        if mode is None:
            return
        if mode.get() == 'list':
            self.id_label_var.set("거래처 목록 모드   (입력 불필요 — [생성]을 누르세요)")
        else:
            self.id_label_var.set(self._default_id_label(DOC_BY_KEY['ds']))

    # --- 동작 --------------------------------------------------------------

    def _change_data_file(self) -> None:
        current = effective_data_file()
        dialog = SetupDialog(self.master, current, first_run=False)
        self.master.wait_window(dialog)
        if dialog.result:
            self._refresh_data_path()
            self._append(f"데이터 파일 변경: {dialog.result}\n", 'meta')

    def ensure_data_file(self) -> None:
        """첫 실행 — 데이터 파일이 없으면 지정 창을 띄운다"""
        path = effective_data_file()
        if path and path.exists():
            return
        dialog = SetupDialog(self.master, path, first_run=True)
        self.master.wait_window(dialog)
        self._refresh_data_path()

    def _collect_ids(self) -> list[str]:
        raw = self.id_text.get('1.0', 'end')
        return [line.strip() for line in raw.splitlines() if line.strip()]

    def _run(self) -> None:
        if self.proc is not None:
            return

        path = effective_data_file()
        if not path or not path.exists():
            messagebox.showerror(
                "데이터 파일 없음",
                "NOAH_SO_PO_DN.xlsx를 먼저 지정하세요.\n[변경...] 버튼을 누르세요.")
            return

        if data_file_locked(path):
            messagebox.showwarning(
                "파일 사용 중",
                "NOAH_SO_PO_DN.xlsx를 다른 프로그램이 사용 중입니다.\n\n"
                "Excel에서 파일을 닫거나 OneDrive 동기화가 끝난 뒤\n"
                "다시 시도하세요.")
            return

        doc_key = self.doc_var.get()
        ids = self._collect_ids()
        options = {k: v.get() for k, v in self.option_vars.items()}

        list_mode = list_mode_selected(doc_key, ids, options)
        if not ids and not list_mode:
            messagebox.showwarning("입력 없음", "ID를 한 줄에 하나씩 입력하세요.")
            return

        # 여러 건을 못 받는 CLI에 줄을 여러 개 넘기면 argparse가 죽는다 — 미리 막는다
        if not list_mode and len(ids) > 1 and not DOC_BY_KEY[doc_key]['multi']:
            messagebox.showwarning(
                "한 번에 하나만",
                f"{DOC_BY_KEY[doc_key]['label']}은(는) 한 번에 하나만 조회합니다.\n\n"
                f"입력 {len(ids)}줄 중 하나만 남기고 다시 실행하세요.")
            return

        cmd = build_command(doc_key, ids, options)

        self._clear_log()
        self._append(f"$ {' '.join(cmd[1:])}\n\n", 'meta')

        try:
            self.proc = subprocess.Popen(
                cmd,
                cwd=str(APP_DIR),
                env=child_env(),
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                stdin=subprocess.DEVNULL,
                text=True,
                encoding='utf-8',
                errors='replace',
                creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
            )
        except OSError as e:
            self._append(f"[오류] 실행 실패: {e}\n", 'error')
            self.proc = None
            return

        self.run_btn.state(['disabled'])
        self.stop_btn.state(['!disabled'])

        threading.Thread(target=self._pump, args=(self.proc,), daemon=True).start()
        self.after(50, self._drain)

    def _pump(self, proc: subprocess.Popen[str]) -> None:
        """자식 stdout을 큐로 옮긴다 (워커 스레드)"""
        if proc.stdout is not None:
            for line in proc.stdout:
                self.queue.put(('log', line.rstrip('\n')))
        proc.wait()
        self.queue.put(('done', proc.returncode))

    def _drain(self) -> None:
        """큐 → 로그 위젯 (GUI 스레드)"""
        finished = False
        code = 0
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == 'log':
                    line = str(payload)
                    if 'PermissionError' in line:
                        # 실행 직전 검사를 통과했더라도 그 사이에 잠길 수 있다
                        self.saw_lock_error = True
                    tag = ('error' if ('[오류]' in line or 'Error' in line)
                           else 'warn' if ('[경고]' in line or '[주의]' in line)
                           else None)
                    self._append(line + '\n', tag)
                else:
                    finished = True
                    code = int(payload)  # type: ignore[arg-type]
        except Empty:
            pass

        if finished:
            self._on_finished(code)
        elif self.proc is not None:
            self.after(50, self._drain)

    def _on_finished(self, code: int) -> None:
        self.proc = None
        self.run_btn.state(['!disabled'])
        self.stop_btn.state(['disabled'])
        if code == 0:
            self._append("\n완료되었습니다.\n", 'meta')
        else:
            self._append(f"\n종료 코드 {code} — 위 메시지를 확인하세요.\n", 'error')
        if self.saw_lock_error:
            self._append(LOCK_HINT, 'warn')
            self.saw_lock_error = False

    def _stop(self) -> None:
        if self.proc is None:
            return
        confirm = messagebox.askyesno(
            "생성 중지",
            "생성을 중지할까요?\n\n"
            "작업 중이던 Excel이 백그라운드에 남을 수 있습니다.")
        if not confirm:
            return
        try:
            self.proc.terminate()
        except OSError:
            pass
        self._append("\n[주의] 사용자가 중지했습니다.\n", 'warn')

    def _open_output(self) -> None:
        out = output_dir_for(self.doc_var.get())
        if out is None:
            messagebox.showerror("오류", "출력 폴더를 알 수 없습니다.")
            return
        if not out.exists():
            messagebox.showinfo(
                "폴더 없음",
                f"아직 생성된 문서가 없습니다.\n\n{out}")
            return
        os.startfile(str(out))  # noqa: S606 — Windows 전용 도구

    # --- 로그 --------------------------------------------------------------

    def _append(self, text: str, tag: str | None = None) -> None:
        self.log.configure(state='normal')
        self.log.insert('end', text, tag or '')
        self.log.see('end')
        self.log.configure(state='disabled')

    def _clear_log(self) -> None:
        self.log.configure(state='normal')
        self.log.delete('1.0', 'end')
        self.log.configure(state='disabled')


def main() -> int:
    root = tk.Tk()
    version = read_build_info()
    root.title("NOAH 문서 생성기" + (f"  v{version}" if version else ""))
    # 옵션이 가장 많은 문서(납기현황: 라디오 2 + 체크 2)에서도 로그가 충분히 보이는 높이
    root.geometry("760x760")
    try:
        root.call('tk', 'scaling', 1.2)
    except tk.TclError:
        pass

    window = MainWindow(root)
    root.after(200, window.ensure_data_file)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
