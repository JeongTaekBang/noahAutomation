"""
NOAH 문서 생성기 — 사내 배포판 빌드
=====================================

Python 런타임까지 통째로 담은 무설치 배포 zip을 만든다.
받는 사람은 압축을 풀고 `설치.bat`을 누르면 끝이다 (Python 설치 불필요).

Usage:
    python cli_dist/build_portable_gui.py

출력:
    cli_dist/NOAH_문서생성기_배포.zip
      ├── 설치.bat        ← 더블클릭 (LocalAppData로 복사 + 바탕화면 바로가기)
      ├── README.txt
      └── app/            ← 본체
          ├── noah_menu.bat         ← 문서 메뉴 (국내/해외 8종 + DN 출고기록, 콘솔) — 기본 바로가기
          ├── NOAH 문서생성기.vbs   ← GUI 실행 (콘솔 없음) — '(창)' 바로가기
          ├── NOAH 문서생성기.bat   ← GUI 문제 진단용 (콘솔 표시)
          ├── setup_data_path.py    ← 메뉴 첫 실행 때 데이터 파일을 찾아 ini에 적는다
          ├── 제거.bat              ← 설치 폴더 + 바탕화면 바로가기 삭제
          ├── BUILD_INFO.txt        ← 빌드 버전·구성 (GUI 타이틀·문의 대응용)
          ├── noah_gui.py, create_*.py, delivery_status.py
          ├── po_generator/, templates/
          └── python/               ← CPython 3.11 + tkinter + pandas/xlwings

빌드를 임시 폴더에서 하는 이유 두 가지
  1. 프로젝트 폴더가 OneDrive 안에 있다. 런타임 파일 수천 개를 여기에 만들면
     전부 동기화된다. 프로젝트에는 완성된 zip 하나만 남긴다.
  2. Windows MAX_PATH(260자). 프로젝트 경로가 이미 길어서 그 아래에
     python/Lib/site-packages/... 를 풀면 pip가 파일을 못 만든다 (실측 확인).

런타임으로 python.org 임베디드 배포본을 쓰지 않는 이유
  임베디드 배포본에는 tkinter가 없다(_tkinter.pyd, tcl/, Lib/tkinter 전부 부재).
  NuGet CPython 패키지에도 없다(1773개 엔트리 중 tk 관련 0건). 그래서 tkinter와
  pythonw.exe를 모두 포함하는 python-build-standalone 배포본을 쓴다.

런타임 내려받기·핀 대조·트리밍·zip 만들기는 대시보드 배포판과 똑같아서
`build_common.py`(프로젝트 루트)가 갖고 있다. 여기 남는 것은 이 배포판만의 것
— 무엇을 담고(APP_FILES), 어떻게 실행하고(런처), 무엇을 증명하는가(verify).

주의: 이 모듈의 최상위는 **상수와 함수 정의만** 있어야 한다.
  tests/test_noah_gui.py가 이 파일을 경로로 로드해 APP_FILES·parse_pins 등을
  검사한다 — 모듈 로드가 곧 빌드 시작이면 테스트가 빌드를 돌려버린다.
  (예외는 build_common을 찾기 위한 sys.path 한 줄뿐이다.)
"""

from __future__ import annotations

import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
PROJECT_ROOT = HERE.parent

# 공통부(build_common)는 프로젝트 루트에 있다. 이 파일은
# `python cli_dist/build_portable_gui.py`로 실행되므로 sys.path[0]이 cli_dist/ 다
# — 루트를 넣어 줘야 import가 된다. tests는 루트가 이미 sys.path에 있어
# 이 줄이 없어도 되지만, 중복 삽입은 무해하다.
sys.path.insert(0, str(PROJECT_ROOT))

from build_common import (  # noqa: E402 — 위 sys.path 배선 뒤여야 한다
    Stepper,
    canon,  # noqa: F401 — tests가 이 모듈의 속성으로 접근한다 (재export)
    compute_version,
    install_packages,
    install_runtime,
    make_zip,
    parse_pins,  # noqa: F401 — 위와 같음
    prepare,
    trim_runtime,
    verify_env,
    write_build_info,
    write_text,
)

ZIP_PATH = HERE / "NOAH_문서생성기_배포.zip"

# 빌드 작업 폴더 — 짧은 경로 + OneDrive 밖 (위 주석 참고)
BUILD_ROOT = Path(tempfile.gettempdir()) / "noah_build"
APP_DIR = BUILD_ROOT / "app"
PYTHON_DIR = APP_DIR / "python"

# === 런타임 ===
# 검증된 빌드를 고정한다. 배포판은 재현 가능해야 한다.
# 갱신하려면 https://github.com/astral-sh/python-build-standalone/releases 에서
# 새 태그의 cpython-3.11.*-x86_64-pc-windows-msvc-install_only.tar.gz 를 찾아 바꾼다.
RUNTIME_TAG = "20260718"
RUNTIME_FILE = "cpython-3.11.15%2B20260718-x86_64-pc-windows-msvc-install_only.tar.gz"
RUNTIME_URL = (
    "https://github.com/astral-sh/python-build-standalone/releases/download/"
    f"{RUNTIME_TAG}/{RUNTIME_FILE}"
)
RUNTIME_PY_VERSION = re.search(r"cpython-([\d.]+)", RUNTIME_FILE).group(1)  # type: ignore[union-attr]

# === 배포에 포함할 앱 파일 ===
# GUI가 실행하는 CLI는 전부 여기 있어야 한다. 빠지면 그 버튼만 배포판에서 조용히 실패하므로
# verify()가 noah_gui.DOC_TYPES와 대조해 zip 만들기 전에 잡는다.
# 문서 메뉴(noah_menu.bat)가 부르는 스크립트도 마찬가지 — tests/test_noah_menu.py가 대조한다.
APP_FILES = (
    "noah_gui.py",
    "noah_menu.bat",         # 진입점 2: 콘솔 메뉴 (국내/해외 문서만)
    "setup_data_path.py",    # noah_menu.bat 첫 실행 — 데이터 파일 탐색 → ini
    "create_po.py",
    "create_ts.py",
    "create_pi.py",
    "create_fi.py",
    "create_oc.py",
    "create_ci.py",
    "create_pl.py",
    "create_coo.py",
    "delivery_status.py",
    "create_dn.py",
)
APP_DIRS = ("po_generator", "templates")

# 배포에서 반드시 빼야 하는 것
#   user_settings.py — 빌드한 사람의 OneDrive 경로가 박혀 있다. 이게 들어가면
#                      받는 사람 PC에서 ini보다 우선해서 남의 경로를 바라본다.
EXCLUDE_FILES = {"user_settings.py"}

# === 런타임 트리밍 ===
# 기준: repo 전체 grep으로 import 0건 확인된 것만 지운다 (2026-07-30 실측 ~60MB 추가 절감).
# 지운 뒤 verify()가 전체 import + CLI 8종 --help로 안전을 증명한다.
TRIM_GLOBS = (
    "**/*.pdb",
    # setuptools를 지우면 이 .pth도 반드시 함께 — 고아 .pth는 site가 매 실행마다
    # `__import__('_distutils_hack')` 실패를 stderr에 찍는다
    "Lib/site-packages/distutils-precedence.pth",
    # 지운 패키지의 dist-info가 남으면 importlib.metadata가 유령 패키지를 보고한다
    "Lib/site-packages/pip-*.dist-info",
    "Lib/site-packages/setuptools-*.dist-info",
    "Lib/site-packages/PyWin32.chm",      # 도움말 파일 (2.6MB)
    "Lib/site-packages/numpy/**/tests",   # 테스트 16.9MB — pandas/tests와 같은 이유
    "tcl/*.lib",                          # C 링크 스텁 — 런타임 불필요
)
TRIM_DIRS = (
    "Lib/test",
    "Lib/idlelib",
    "Lib/ensurepip",                      # pip 부트스트랩 — 배포판은 pip을 쓰지 않는다
    "Lib/site-packages/pandas/tests",
    "Lib/site-packages/pip",              # 12.7MB — 런타임에 패키지 설치할 일 없음
    "Lib/site-packages/setuptools",       # 9MB — ↑ distutils-precedence.pth와 세트
    "Lib/site-packages/_distutils_hack",
    "Lib/site-packages/pythonwin",        # Pythonwin IDE (mfc140u.dll 등 11MB) — 미사용
    "Lib/site-packages/adodbapi",         # pywin32 부속 DB 어댑터 — 미사용
    "Lib/site-packages/isapi",            # pywin32 부속 IIS 확장 — 미사용
    "Lib/site-packages/numpy/distutils",  # numpy 빌드 도구 3종 — 런타임 미사용
    "Lib/site-packages/numpy/f2py",
    "Lib/site-packages/numpy/_pyinstaller",
    "Scripts",                            # pip이 만든 콘솔 스텁뿐 — pip 제거로 전부 고아
    "tcl/tix8.4.3",                       # Tix 위젯 확장 — tkinter 기본 위젯만 쓴다
    "include",                            # C 헤더 — 런타임 불필요
)
# 유지하는 것 (지우면 안 되는 이유):
#   Lib/site-packages/pywin32.pth·pywin32_system32·win32/lib — pywin32 DLL 로딩 경로.
#     .pth가 지워진 pythonwin을 참조하지만 site는 없는 경로를 조용히 건너뛴다.
#   Lib/site-packages/win32comext — win32com 내부에서 지연 로딩될 수 있어 보수적으로 유지 (4MB)
#   python/Lib/__pycache__ — 표준 라이브러리 기동 속도
#   Lib/distutils — 3.11 표준 라이브러리 (site-packages 쪽 hack만 제거 대상)

# 설치 대상 — LocalAppData는 OneDrive 동기화 대상이 아니다.
# 회사 PC는 바탕화면·문서가 전부 OneDrive로 리디렉션(KFM)되어 있어서,
# 사용자가 압축을 어디에 풀든 그대로 두면 런타임 전체가 동기화된다.
INSTALL_DIR_NAME = "NOAH_DocGen"  # 경로는 ASCII로 (batch에서 안전)

# 바탕화면 바로가기 {이름: app/ 안의 대상}. 콘솔 메뉴와 GUI — 둘 다 같은 CLI·같은 ini를 쓴다.
# 기본은 메뉴다 (2026-11-26 사용자 결정 — 개발 PC에서 쓰는 create_po.bat과 같은 화면이라
# 설명이 쉽다). 그래서 꾸밈 없는 이름을 메뉴가 갖고, GUI는 '(창)'을 붙인다.
# 메뉴 쪽은 .bat이 대상이다 — 바로가기로 실행하면 cmd가 작업 폴더(app/)에서 띄운다.
SHORTCUTS = {
    "NOAH 문서 생성기.lnk": "noah_menu.bat",
    "NOAH 문서 생성기 (창).lnk": "NOAH 문서생성기.vbs",
}

# 만든 문서가 쌓이는 바탕화면 폴더 이름 — 안내문(설치 메시지·README)용.
# 실제 경로는 noah_gui.write_ini가 정한다 (noah_gui.OUTPUT_FOLDER_NAME과 같아야 한다 — tests가 대조).
# 여기서 noah_gui를 임포트하지 않는 건 이 모듈 최상위를 가볍게 두려는 것 (tkinter).
OUTPUT_FOLDER_NAME = "NOAH 문서"

# 예전 판이 만들던 바로가기 — 설치·제거 때 같이 지운다. 업데이트(설치.bat 재실행)는
# SHORTCUTS만 다시 만들므로, 이름이 바뀐 옛 아이콘은 지우지 않으면 바탕화면에 남아
# 같은 메뉴를 가리키는 아이콘이 둘이 된다.
LEGACY_SHORTCUTS = (
    "NOAH 문서 생성기 (메뉴).lnk",  # ~2026-11-25: GUI가 기본 이름, 메뉴가 '(메뉴)'
)

STEP_TOTAL = 7
step = Stepper(STEP_TOTAL)


# === 빌드 단계 (이 배포판 고유) =============================================

def cli_scripts() -> tuple[str, ...]:
    """--help 스모크 대상 — APP_FILES 중 파이썬 CLI (GUI 본체와 .bat 제외)"""
    return tuple(name for name in APP_FILES
                 if name.endswith(".py") and name != "noah_gui.py")


def copy_app() -> None:
    step("앱 파일 복사")
    for name in APP_FILES:
        shutil.copy2(PROJECT_ROOT / name, APP_DIR / name)
    for name in APP_DIRS:
        shutil.copytree(
            PROJECT_ROOT / name, APP_DIR / name,
            ignore=shutil.ignore_patterns("__pycache__", "*.pyc", "Old", *EXCLUDE_FILES),
        )

    leaked = [p.name for p in APP_DIR.rglob("*") if p.name in EXCLUDE_FILES]
    if leaked:
        raise RuntimeError(f"배포에 들어가면 안 되는 파일이 포함됨: {leaked}")

    print(f"  파일 {len(APP_FILES)}개 + 폴더 {len(APP_DIRS)}개")


def create_launchers(version: str) -> None:
    step("런처 · 설치/제거 스크립트")

    # 바탕화면 바로가기 생성/삭제 헬퍼 — 배치의 PowerShell이 아니라 **동봉한 python**으로.
    #
    # WScript.Shell(WshShortcut)은 경로를 시스템 ANSI 코드페이지로 변환한다.
    # 이 회사 PC들은 로캘이 en-US(CP1252)라 한글 경로("바탕 화면", 바로가기 이름)가
    # `?`로 깨져 E_INVALIDARG로 실패한다 (2026-07-30 설치 왕복 테스트 실측 —
    # PowerShell -EncodedCommand로 인자 전달을 고쳐도 COM 내부에서 다시 깨진다).
    # pywin32의 IShellLinkW + SHGetFolderPath는 전 구간 유니코드라 로캘과 무관하고,
    # 바탕화면 경로도 KFM(OneDrive 리디렉션)을 따라간다 (%USERPROFILE%\Desktop 금지).
    write_text(APP_DIR / "_make_shortcut.py", f'''"""바탕화면 바로가기 생성/삭제 — 설치.bat/제거.bat 전용 (사람이 직접 실행할 일 없음)

WScript.Shell은 시스템 ANSI 코드페이지(en-US PC는 CP1252)로 경로를 변환해
한글이 ?로 깨진다. IShellLinkW는 유니코드라 로캘과 무관하다 (빌드 스크립트 주석 참조).

Usage:
    python _make_shortcut.py create | remove
"""
import sys
from pathlib import Path

import pythoncom
from win32com.shell import shell, shellcon

APP_DIR = Path(__file__).resolve().parent
SHORTCUTS = {SHORTCUTS!r}  # {{바로가기 이름: app/ 안의 대상}}
LEGACY_SHORTCUTS = {LEGACY_SHORTCUTS!r}  # 예전 판의 바로가기 — 설치·제거 때 지운다


def desktop() -> Path:
    """바탕화면 — KFM(OneDrive 리디렉션) 반영"""
    return Path(shell.SHGetFolderPath(0, shellcon.CSIDL_DESKTOPDIRECTORY, None, 0))


def _unlink(names) -> None:
    for name in names:
        try:
            (desktop() / name).unlink()
        except FileNotFoundError:
            pass


def create() -> None:
    _unlink(LEGACY_SHORTCUTS)
    for name, target in SHORTCUTS.items():
        link = pythoncom.CoCreateInstance(
            shell.CLSID_ShellLink, None, pythoncom.CLSCTX_INPROC_SERVER, shell.IID_IShellLink)
        link.SetPath(str(APP_DIR / target))
        link.SetWorkingDirectory(str(APP_DIR))
        link.QueryInterface(pythoncom.IID_IPersistFile).Save(str(desktop() / name), 0)


def remove() -> None:
    _unlink(LEGACY_SHORTCUTS)
    _unlink(SHORTCUTS)


if __name__ == "__main__":
    if len(sys.argv) != 2 or sys.argv[1] not in ("create", "remove"):
        print(__doc__)
        sys.exit(2)
    create() if sys.argv[1] == "create" else remove()
''')

    # GUI 실행 — pythonw로 콘솔 없이. (콘솔 메뉴 noah_menu.bat은 레포 파일을 그대로 담는다 —
    # 동봉 python\\ 을 스스로 찾으므로 배포판용 런처를 따로 만들 필요가 없다)
    write_text(APP_DIR / "NOAH 문서생성기.vbs", '''Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
appDir = fso.GetParentFolderName(WScript.ScriptFullName)
sh.CurrentDirectory = appDir
sh.Run """" & appDir & "\\python\\pythonw.exe"" ""noah_gui.py""", 0, False
''')

    # 진단용 — 콘솔에 오류가 보이게
    write_text(APP_DIR / "NOAH 문서생성기.bat", '''@echo off
chcp 65001 >nul
title NOAH 문서 생성기 (진단 모드)
cd /d "%~dp0"
python\\python.exe noah_gui.py
echo.
echo 창이 닫히면 위 메시지를 확인하세요.
pause
''')

    # 제거 — 설치 폴더와 바탕화면 바로가기 삭제.
    #   자기 자신이 삭제 대상 폴더 안에 있으므로 %TEMP%로 복사한 뒤 그쪽을 실행한다.
    #   start(비동기)여야 한다 — call은 부모 cmd(CWD가 설치 폴더 안)를 살려둬 rd가 실패한다.
    #   taskkill은 쓰지 않는다 — 개발 PC의 무관한 python까지 잡는다. 잠겨서 못 지우면 안내만.
    write_text(APP_DIR / "제거.bat", f'''@echo off
chcp 65001 >nul
title NOAH 문서 생성기 제거
set "TARGET=%LOCALAPPDATA%\\{INSTALL_DIR_NAME}"

if /i "%~1"=="GO" goto :run

echo.
echo  NOAH 문서 생성기 제거
echo  ----------------------------------------
echo  다음 폴더를 삭제합니다: %TARGET%
echo  (만든 문서와 NOAH_SO_PO_DN.xlsx는 삭제되지 않습니다)
echo.
choice /c YN /n /m "  제거하시겠습니까? [Y/N] "
if errorlevel 2 exit /b 0

copy /y "%~f0" "%TEMP%\\noah_uninstall.bat" >nul
start "" "%TEMP%\\noah_uninstall.bat" GO
exit

:run
cd /d "%TEMP%"
ping -n 2 127.0.0.1 >nul
rem 바로가기 먼저 — 삭제에 폴더 안의 python이 필요하다 (실패해도 계속)
"%TARGET%\\python\\python.exe" -B "%TARGET%\\_make_shortcut.py" remove >nul 2>&1
rd /s /q "%TARGET%" 2>nul
if exist "%TARGET%" (
    echo  [오류] 일부 파일을 지우지 못했습니다.
    echo  NOAH 문서 생성기가 실행 중이면 닫고 다시 실행하세요.
    pause
    exit /b 1
)
echo.
echo  제거되었습니다.
pause
exit /b 0
''')

    # 설치 — LocalAppData로 복사 + 바탕화면 바로가기
    #   /XF noah_config.ini : 업데이트 시 사용자가 지정한 데이터 파일 경로를 지운다면
    #                          매번 마법사를 다시 띄우게 된다. 설정은 보존한다.
    #   /R:1 /W:1 : 기본값(재시도 100만×30초)은 앱이 켜져 있으면 무한 대기처럼 보인다.
    #               실행 중 잠김은 재시도로 안 풀리므로 빨리 실패하고 안내한다.
    write_text(BUILD_ROOT / "설치.bat", f'''@echo off
chcp 65001 >nul
title NOAH 문서 생성기 설치
set "TARGET=%LOCALAPPDATA%\\{INSTALL_DIR_NAME}"

echo.
echo  NOAH 문서 생성기 설치  (v{version})
echo  ----------------------------------------
echo  설치 위치: %TARGET%
echo.
echo  복사 중입니다. 1~2분 걸립니다...
echo.

robocopy "%~dp0app" "%TARGET%" /MIR /XF noah_config.ini /R:1 /W:1 /NFL /NDL /NJH /NJS /NP >nul
if %ERRORLEVEL% GEQ 8 (
    echo  [오류] 파일 복사에 실패했습니다.
    echo  NOAH 문서 생성기가 실행 중이면 닫고 다시 실행하세요.
    pause
    exit /b 1
)

rem 예전 판은 만든 문서를 공유 폴더에 썼다 — ini는 보존되므로 여기서 바탕화면\\NOAH 문서로 옮긴다
rem (처음 설치면 ini가 없어 아무것도 안 한다. 실패해도 설치는 계속)
"%TARGET%\\python\\python.exe" -B "%TARGET%\\setup_data_path.py" --migrate-output

"%TARGET%\\python\\python.exe" -B "%TARGET%\\_make_shortcut.py" create
if %ERRORLEVEL% NEQ 0 (
    echo  [경고] 바탕화면 바로가기를 만들지 못했습니다.
    echo  설치 폴더의 "noah_menu.bat" 으로 직접 실행할 수 있습니다.
)

echo.
echo  설치가 끝났습니다.
echo  바탕화면에 아이콘 2개가 생겼습니다:
echo    [NOAH 문서 생성기]       번호를 골라 쓰는 메뉴 - 문서 8종 + DN 출고기록 (기본)
echo    [NOAH 문서 생성기 (창)]  창(GUI) - 메뉴의 기능 + 납기현황 회신
echo  만든 문서는 바탕화면의 [{OUTPUT_FOLDER_NAME}] 폴더에 저장됩니다.
echo.
pause
''')

    write_text(BUILD_ROOT / "README.txt", f'''NOAH 문서 생성기 — 설치 안내  (v{version})
================================

[설치]
  1. 이 폴더의 "설치.bat" 을 더블클릭하세요.
  2. 바탕화면에 아이콘 2개가 생깁니다.
       [NOAH 문서 생성기]        메뉴 — 번호를 골라 문서를 만듭니다 (기본)
       [NOAH 문서 생성기 (창)]   창(GUI) — 메뉴의 기능 + 납기현황 회신
     평소에는 메뉴를 쓰면 됩니다. 두 아이콘은 같은 데이터 파일·같은 설정을 씁니다.
  3. 처음 실행하면 한 번 NOAH_SO_PO_DN.xlsx 위치를 정합니다.
       메뉴 — OneDrive에서 자동으로 찾아 보여주므로 Enter만 누르면 됩니다
              (못 찾으면 경로를 붙여넣으세요. 나중에 바꾸려면 메뉴의 [P])
       창   — 파일 선택 창

[메뉴 쓰는 법]
  번호를 넣고 Enter → 묻는 번호(주문번호·DN 번호 등)를 넣고 Enter.
    [국내]  1 발주서(PO)   2 거래명세표
    [해외]  3 Proforma Invoice   4 Final Invoice   5 Order Confirmation
            6 Commercial Invoice   7 Packing List   8 원산지증명서(COO)
    [데이터 입력]  9 DN 출고기록 입력 (아래 [DN 출고기록] 참고)
    [P] 데이터 파일 경로 변경   [0] 종료

[DN 출고기록 — 메뉴 9번]
  공장 출고리스트를 읽어 NOAH_SO_PO_DN.xlsx의 DN_국내에 출고 내역을 추가합니다.
  문서를 만드는 다른 항목과 달리 데이터 파일에 직접 씁니다.
  - 기간 코드(예: P11)를 넣으면 공유 폴더의
      noahAutomation\\po_reconciliation\\<연도>\\<기간>\\ 안의 *리스트*.xlsx 를 읽습니다.
  - [1] 미리보기로 추가될 행을 먼저 확인하세요. [2]도 보여 준 뒤 한 번 더 묻습니다.
  - 쓰기 전 데이터 파일 사본이 [{OUTPUT_FOLDER_NAME}]\\generated_dn\\backup 에 남습니다.
  - 데이터 파일에 쓰므로 공유 폴더 편집 권한이 필요합니다.
  - 다른 PC에서 NOAH_SO_PO_DN.xlsx를 열어 둔 사람이 없을 때 실행하세요.
    이 PC에서 열려 있는 것은 프로그램이 알아채고 멈추지만, 다른 PC는 알 수 없습니다.

[만든 문서는 어디에?]
  바탕화면의 [{OUTPUT_FOLDER_NAME}] 폴더에 문서 종류별로 저장됩니다.
    generated_po = 발주서, generated_ts = 거래명세표, generated_fi = Final Invoice …
  저장 폴더는 메뉴 화면 맨 위에도 표시됩니다.
  문서를 만들 때는 데이터 파일(NOAH_SO_PO_DN.xlsx)을 공유 폴더에서 읽기만 합니다.
  ※ 예전 판은 공유 폴더에 저장했습니다. 업데이트하면 저장 위치가 바뀌고,
     예전에 만든 문서는 공유 폴더에 그대로 남아 있습니다.

[준비물]
  - Excel 데스크톱 (문서 생성에 Excel을 사용합니다)
  - NOAH_SO_PO_DN.xlsx 가 OneDrive로 "동기화된" 상태
    ※ 웹 링크(https://...)는 사용할 수 없습니다.
       OneDrive 웹에서 파일을 열고 [내 파일에 바로가기 추가]를 누른 뒤,
       동기화가 끝나면 메뉴의 [P](창에서는 [파일 찾기])로 다시 지정하세요.

[만들 수 있는 문서]
  발주서(PO) · 거래명세표(TS) · Proforma Invoice(PI)
  Final Invoice(FI) · Order Confirmation(OC)
  Commercial Invoice(CI) · Packing List(PL) · 원산지증명서(COO)

[납기현황 회신 — 창(GUI)에서만]
  거래처가 "언제 나오냐"고 물을 때 보낼 미출고 현황표를 만듭니다.
  [NOAH 문서 생성기 (창)]을 열어 문서 종류에서 [납기현황]을 고르고
  사업자등록번호(또는 거래처명 일부)를 넣으세요.
  - 사업자번호를 모르면 [거래처 목록]을 골라 [생성] — 미출고가 있는 거래처가 나옵니다.
  - [메일 초안 만들기]를 켜면 본문에 표가 들어간 회신 메일이 열립니다 (보내기는 직접 확인).

[버전 확인]
  메뉴 화면 맨 위와 창 제목에 버전이 표시됩니다 (예: v{version}).
  문의하실 때 이 버전을 알려주시면 빠르게 확인할 수 있습니다.

[업데이트]
  새 zip을 받아 "설치.bat" 을 다시 실행하면 됩니다.
  지정해 둔 데이터 파일 경로는 그대로 유지됩니다.
  ※ 메뉴나 창이 켜져 있으면 업데이트가 실패할 수 있습니다. 닫고 실행하세요.

[제거]
  설치 폴더(%LOCALAPPDATA%\\{INSTALL_DIR_NAME})의 "제거.bat" 을 실행하세요.
  프로그램과 설정이 삭제됩니다. 만든 문서와 NOAH_SO_PO_DN.xlsx는 삭제되지 않습니다.

[문제가 생기면]
  콘솔 메뉴는 오류가 창에 그대로 보입니다 — 그 내용을 담당자에게 전달해 주세요.
  GUI는 설치 폴더(%LOCALAPPDATA%\\{INSTALL_DIR_NAME})의
  "NOAH 문서생성기.bat" 을 실행하면 검은 창에 오류 메시지가 표시됩니다.
''')
    print("  설치.bat / 제거.bat / README.txt / GUI 런처 2종 (+ 레포의 noah_menu.bat)")


def verify() -> None:
    """배포 전 스모크 — 여기서 걸러야 받는 사람이 안 겪는다"""
    print("\n  [검증] 런타임 import...")
    result = subprocess.run(
        [str(PYTHON_DIR / "python.exe"), "-B", "-c",
         # win32com.shell(win32comext)은 _make_shortcut.py가 쓴다 — 트리밍되면 여기서 걸리게
         "import tkinter, pandas, openpyxl, xlwings, win32com.client, pythoncom;"
         "from win32com.shell import shell, shellcon;"
         "print('  OK  tkinter', tkinter.TkVersion, '| pandas', pandas.__version__,"
         "'| xlwings', xlwings.__version__)"],
        env=verify_env(),
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    print(result.stdout.rstrip() or result.stderr.rstrip())
    if result.returncode != 0:
        raise RuntimeError("런타임 검증 실패 — 위 오류를 확인하세요.")

    # GUI 로드 + "버튼이 부르는 CLI가 실제로 복사됐는지" + BUILD_INFO 존재를 한 번에 본다.
    # APP_FILES에 넣는 걸 잊으면 여기서 걸린다 — 안 걸리면 받는 사람이 그 버튼에서 겪는다.
    # 판정 자체는 noah_gui가 소유한다 (missing_scripts/read_build_info — 테스트와 동일 판정).
    print("  [검증] GUI 문서 종류 ↔ 배포 파일...")
    result = subprocess.run(
        [str(PYTHON_DIR / "python.exe"), "-B", "-c",
         "import sys\n"
         "import noah_gui\n"
         "missing = noah_gui.missing_scripts()\n"
         "if missing:\n"
         "    print('  누락:', missing)\n"
         "    sys.exit(1)\n"
         "if not noah_gui.read_build_info():\n"
         "    print('  누락: BUILD_INFO.txt')\n"
         "    sys.exit(1)\n"
         "print('  OK  문서 종류', len(noah_gui.DOC_TYPES), '종 — CLI·BUILD_INFO 포함')\n"],
        cwd=str(APP_DIR),
        env=verify_env(),
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    print(result.stdout.rstrip() or result.stderr.rstrip())
    if result.returncode != 0:
        raise RuntimeError("GUI 검증 실패 — APP_FILES에 빠진 CLI가 있는지 확인하세요.")

    # CLI 전수 스모크 — 트리밍이 import를 깨지 않았다는 안전망.
    # --help는 argparse가 도움말을 찍고 0으로 끝나므로, 모듈 import 전체가 검증된다.
    clis = cli_scripts()
    print(f"  [검증] CLI --help 스모크 ({len(clis)}종, ~30초)...")
    failures: list[str] = []
    for name in clis:
        try:
            result = subprocess.run(
                [str(PYTHON_DIR / "python.exe"), "-B", name, "--help"],
                cwd=str(APP_DIR), env=verify_env(), timeout=120,
                capture_output=True, text=True, encoding="utf-8", errors="replace",
            )
        except subprocess.TimeoutExpired:
            failures.append(f"{name}: 120초 초과 (멈춤)")
            continue
        if result.returncode != 0:
            tail = (result.stderr or result.stdout).strip().splitlines()[-5:]
            failures.append(f"{name} (코드 {result.returncode})\n      " + "\n      ".join(tail))
    if failures:
        for failure in failures:
            print(f"  실패: {failure}")
        raise RuntimeError("CLI 스모크 실패 — 트리밍이 과했거나 의존성이 빠졌습니다.")
    print(f"  OK  {len(clis)}종 전부 실행 가능")


def build() -> int:
    version = compute_version()
    print(f"  빌드 버전: {version}")

    step("빌드 폴더 준비")
    prepare(BUILD_ROOT, APP_DIR)

    step("Python 런타임 (tkinter 포함)")
    install_runtime(RUNTIME_URL, RUNTIME_TAG, BUILD_ROOT, PYTHON_DIR)

    step("패키지 설치 + 버전 대조 (2~3분)")
    packages = install_packages(PYTHON_DIR, HERE / "requirements.txt")

    step("런타임 트리밍")
    trim_runtime(PYTHON_DIR, TRIM_GLOBS, TRIM_DIRS)

    copy_app()
    write_build_info(APP_DIR, version, packages, RUNTIME_PY_VERSION, RUNTIME_TAG)
    create_launchers(version)
    verify()

    step("배포 zip 생성")
    make_zip(ZIP_PATH, BUILD_ROOT, APP_DIR, PYTHON_DIR)

    print(f"\n{'=' * 56}\n  빌드 완료  (v{version})\n{'=' * 56}")
    print("  배포 방법:")
    print(f"    1. {ZIP_PATH.name} 을 전달")
    print("    2. 받는 사람은 압축을 풀고 '설치.bat' 더블클릭")
    print()
    print("  ※ 이 zip에는 회사 로고·서명이 든 템플릿이 들어 있습니다. 사내 전달용입니다.")
    return 0


if __name__ == "__main__":
    sys.exit(build())
