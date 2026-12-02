"""NOAH 대시보드 — 사내 배포판 빌드
=====================================

Python 런타임까지 담은 무설치 배포 zip을 만든다. 받는 사람은 압축을 풀고
`설치.bat`을 누르면 끝이다 (Python 설치 불필요).

Usage:
    python dashboard_dist/build_portable_dashboard.py

출력:
    dashboard_dist/NOAH_대시보드_배포.zip
      ├── 설치.bat        ← 더블클릭 (LocalAppData로 복사 + 바탕화면 바로가기)
      ├── README.txt
      └── app/
          ├── NOAH 대시보드.vbs   ← 평소 실행 (콘솔 없음)
          ├── NOAH 대시보드.bat   ← 문제 진단용 (콘솔 표시)
          ├── 설정.bat            ← 데이터 파일(noah_data.db) 다시 지정 — 파일 대화상자
          ├── 제거.bat
          ├── BUILD_INFO.txt
          ├── _run_dashboard.py   ← 데이터 파일 확인(없으면 OneDrive에서 찾기) → streamlit → 브라우저
          ├── dashboard.py, po_generator/, sql/
          └── python/             ← CPython 3.11 + streamlit/plotly/pandas

데이터 파일은 첫 실행에 기동기가 OneDrive를 뒤져 찾고 [예] 한 번으로 확정한다(noah_config.ini에
기록). 기동기는 문자열로 찍어 내지 않고 실제 파일(`dashboard_dist/_run_dashboard.py`)로 두어
테스트가 흐름을 직접 부른다 (`tests/test_dashboard_launcher.py`).

런타임 내려받기·핀 3자 대조·트리밍·zip 만들기는 문서생성기 배포판과 똑같아서
`build_common.py`(프로젝트 루트)가 갖고 있다. 여기 있는 것은 대시보드만의 것이다.

**dashboard.py를 고치지 않는다.** 예전 빌드(build_dist.py)는 `po_generator` import를
문자열 치환으로 걷어내 standalone 파일을 만들었는데, import가 한 줄 바뀌자 패턴이
안 맞아 빌드가 통째로 죽었고 배포본이 4개월 낡았다. 지금은 `po_generator/`를 그대로
동봉해 dashboard.py를 무수정으로 돌린다 — import가 늘어도 빌드는 안 깨진다.

주의: 이 모듈의 최상위는 **상수와 함수 정의만** 있어야 한다 (tests가 경로로 로드한다).
  예외는 build_common을 찾기 위한 sys.path 한 줄뿐이다.
"""

from __future__ import annotations

import contextlib
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
PROJECT_ROOT = HERE.parent

# 공통부는 프로젝트 루트에 있다. 이 파일은 `python dashboard_dist/...`로 실행되므로
# sys.path[0]이 dashboard_dist/ 다 — 루트를 넣어 줘야 import가 된다.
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

ZIP_PATH = HERE / "NOAH_대시보드_배포.zip"

# 빌드 작업 폴더 — 짧은 경로 + OneDrive 밖.
# 문서생성기와 다른 이름이어야 한다 (두 빌드를 연달아 돌려도 서로 지우지 않게).
BUILD_ROOT = Path(tempfile.gettempdir()) / "noah_dash_build"
APP_DIR = BUILD_ROOT / "app"
PYTHON_DIR = APP_DIR / "python"

# === 런타임 ===
# 문서생성기와 같은 배포본을 쓴다 — 캐시(%TEMP%)를 공유해 두 번째 빌드는 내려받기가 없다.
RUNTIME_TAG = "20260718"
RUNTIME_FILE = "cpython-3.11.15%2B20260718-x86_64-pc-windows-msvc-install_only.tar.gz"
RUNTIME_URL = (
    "https://github.com/astral-sh/python-build-standalone/releases/download/"
    f"{RUNTIME_TAG}/{RUNTIME_FILE}"
)
RUNTIME_PY_VERSION = re.search(r"cpython-([\d.]+)", RUNTIME_FILE).group(1)  # type: ignore[union-attr]

# === 배포에 포함할 앱 파일 ===
APP_FILES = ("dashboard.py",)
# po_generator — dashboard.py가 config(DB·워크북 경로), db_schema 3개, integrity(정합성 검사),
#   snapshot(마감 후 변동)을 쓴다.
#   패키지 __init__을 비워 둔 덕에 config·db_schema·snapshot은 표준 라이브러리만, integrity는
#   거기에 pandas만 더 의존한다 (openpyxl·xlwings가 딸려오지 않는다 — po_generator/__init__.py
#   주석 참조, tests/test_dashboard_dist.py가 감시).
APP_DIRS = ("po_generator",)
# 이 폴더(dashboard_dist/)에서 앱 폴더로 그대로 가는 것 — 배포판에서만 쓰는 기동기.
#   데이터 파일 탐색은 po_generator/onedrive.py (문서생성기와 같은 규칙)
DIST_FILES = ("_run_dashboard.py",)

# 배포에서 반드시 빼야 하는 것
#   user_settings.py — 빌드한 사람의 OneDrive 경로가 박혀 있다. 이게 들어가면
#                      받는 사람 PC에서 ini보다 우선해서 남의 경로를 바라본다.
EXCLUDE_FILES = {"user_settings.py"}

INSTALL_DIR_NAME = "NOAH_Dashboard"  # 경로는 ASCII로 (batch에서 안전)
SHORTCUT_NAME = "NOAH 대시보드.lnk"

# === 런타임 트리밍 ===
# 기준: 실측으로 "안 쓰인다"를 확인한 것만 지운다. 지운 뒤 verify()가 증명한다.
#
# pyarrow (설치 직후 84MB) — `import pyarrow`는 lib/ipc/types/util만,
#   streamlit은 여기에 _compute를 더 얹는다 (실측). parquet/flight/dataset/
#   substrait/acero/gandiva는 어느 경로에서도 로드되지 않는다.
#   → arrow.dll · arrow_compute.dll · arrow_python.dll · lib/_compute .pyd 는 남긴다.
# plotly (58MB) — dashboard.py는 st.plotly_chart만 쓴다 (write_html·plotly.offline 0건).
#   package_data의 plotly.min.js는 오프라인 HTML 출력용, widgetbundle.js는 Jupyter 위젯용이고,
#   브라우저 렌더링은 streamlit이 자기 번들로 한다. labextension은 JupyterLab 확장이라 무관.
#   **package_data/templates는 남긴다** — 테마 토글의 `pio.templates.default = "plotly"`/
#   `"plotly_dark"`가 그 JSON을 읽는다. package_data를 폴더째 지웠던 판(2026-07-31~11-30)은
#   첫 화면부터 FileNotFoundError로 죽었는데, verify가 스크립트를 실행하지 않아 몰랐다
#   → verify가 AppTest로 페이지를 실제로 돌린다 (_verify_pages).
# pydeck (14MB) — st.map/st.pydeck_chart를 안 쓴다. nbextension은 Jupyter 자산.
# tkinter/tcl — 대시보드는 GUI 창을 만들지 않는다 (안내 대화상자는 ctypes MessageBoxW).
TRIM_GLOBS = (
    "**/*.pdb",
    "Lib/site-packages/distutils-precedence.pth",
    "Lib/site-packages/pip-*.dist-info",
    "Lib/site-packages/setuptools-*.dist-info",
    "Lib/site-packages/PyWin32.chm",
    "Lib/site-packages/numpy/**/tests",
    # pyarrow — 링크 스텁과 미사용 컴포넌트
    "Lib/site-packages/pyarrow/*.lib",
    "Lib/site-packages/pyarrow/arrow_flight*.dll",
    "Lib/site-packages/pyarrow/arrow_substrait*.dll",
    "Lib/site-packages/pyarrow/arrow_dataset*.dll",
    "Lib/site-packages/pyarrow/arrow_acero*.dll",
    "Lib/site-packages/pyarrow/parquet*.dll",
    "Lib/site-packages/pyarrow/gandiva*.dll",
    "Lib/site-packages/pyarrow/_flight*.pyd",
    "Lib/site-packages/pyarrow/_substrait*.pyd",
    "Lib/site-packages/pyarrow/_dataset*.pyd",
    "Lib/site-packages/pyarrow/_acero*.pyd",
    "Lib/site-packages/pyarrow/_parquet*.pyd",
    "Lib/site-packages/pyarrow/_gandiva*.pyd",
    # plotly — 오프라인 HTML·Jupyter 위젯 번들 (templates/는 남긴다 — 위 주석)
    "Lib/site-packages/plotly/package_data/plotly.min.js",
    "Lib/site-packages/plotly/package_data/widgetbundle.js",
    # tkinter 확장 모듈 / Tcl-Tk DLL
    "_tkinter.pyd",
    "DLLs/_tkinter.pyd",
    "tcl86t.dll",
    "tk86t.dll",
)
TRIM_DIRS = (
    "Lib/test",
    "Lib/idlelib",
    "Lib/ensurepip",
    "Lib/tkinter",
    "tcl",
    "Lib/site-packages/pandas/tests",
    "Lib/site-packages/pip",
    "Lib/site-packages/setuptools",
    "Lib/site-packages/_distutils_hack",
    "Lib/site-packages/pythonwin",
    "Lib/site-packages/adodbapi",
    "Lib/site-packages/isapi",
    "Lib/site-packages/numpy/distutils",
    "Lib/site-packages/numpy/f2py",
    "Lib/site-packages/numpy/_pyinstaller",
    "Scripts",
    "include",
    # pyarrow — 테스트·C++ 헤더·소스
    "Lib/site-packages/pyarrow/tests",
    "Lib/site-packages/pyarrow/include",
    "Lib/site-packages/pyarrow/src",
    "Lib/site-packages/pyarrow/parquet",
    # plotly / pydeck — Jupyter 자산과 px.data 예제 데이터
    "Lib/site-packages/plotly/labextension",
    "Lib/site-packages/plotly/package_data/datasets",
    "Lib/site-packages/pydeck/nbextension",
)
# 유지하는 것:
#   pywin32.pth · pywin32_system32 · win32 · win32com(ext) — 설치.bat의 바로가기가 쓴다.
#   streamlit/static — 프런트엔드 번들 그 자체다. 지우면 빈 화면이 된다.

STEP_TOTAL = 7
step = Stepper(STEP_TOTAL)


# === 빌드 단계 (이 배포판 고유) =============================================

def copy_app() -> None:
    step("앱 파일 복사")
    for name in APP_FILES:
        shutil.copy2(PROJECT_ROOT / name, APP_DIR / name)
    for name in DIST_FILES:
        shutil.copy2(HERE / name, APP_DIR / name)
    for name in APP_DIRS:
        shutil.copytree(
            PROJECT_ROOT / name, APP_DIR / name,
            ignore=shutil.ignore_patterns("__pycache__", "*.pyc", "Old", *EXCLUDE_FILES),
        )
    # sql/ — dashboard.py가 order_book.sql을 읽는다. 폴더째 담되 xlsx는 뺀다
    # (개별 파일을 나열하면 쿼리가 늘 때 조용히 빠진다).
    shutil.copytree(
        PROJECT_ROOT / "sql", APP_DIR / "sql",
        ignore=shutil.ignore_patterns("*.xlsx", "__pycache__"),
    )

    leaked = [p.name for p in APP_DIR.rglob("*") if p.name in EXCLUDE_FILES]
    if leaked:
        raise RuntimeError(f"배포에 들어가면 안 되는 파일이 포함됨: {leaked}")

    sql_count = len(list((APP_DIR / "sql").glob("*.sql")))
    print(f"  dashboard.py + {', '.join(DIST_FILES)} + po_generator/ + sql/ ({sql_count}개)")


def create_launchers(version: str) -> None:
    step("런처 · 설치/제거 스크립트")

    # 바탕화면 바로가기 — WScript.Shell은 시스템 ANSI 코드페이지로 경로를 변환해
    # 한글이 ?로 깨진다(회사 PC 로캘 en-US). IShellLinkW는 유니코드라 로캘과 무관하고
    # 바탕화면 경로도 KFM(OneDrive 리디렉션)을 따라간다. 경위는 cli_dist 쪽 주석에 있다.
    write_text(APP_DIR / "_make_shortcut.py", f'''"""바탕화면 바로가기 생성/삭제 — 설치.bat/제거.bat 전용

Usage:
    python _make_shortcut.py create | remove
"""
import sys
from pathlib import Path

import pythoncom
from win32com.shell import shell, shellcon

APP_DIR = Path(__file__).resolve().parent
SHORTCUT_NAME = {SHORTCUT_NAME!r}
TARGET = APP_DIR / "NOAH 대시보드.vbs"


def desktop() -> Path:
    """바탕화면 — KFM(OneDrive 리디렉션) 반영"""
    return Path(shell.SHGetFolderPath(0, shellcon.CSIDL_DESKTOPDIRECTORY, None, 0))


def create() -> None:
    link = pythoncom.CoCreateInstance(
        shell.CLSID_ShellLink, None, pythoncom.CLSCTX_INPROC_SERVER, shell.IID_IShellLink)
    link.SetPath(str(TARGET))
    link.SetWorkingDirectory(str(APP_DIR))
    link.QueryInterface(pythoncom.IID_IPersistFile).Save(str(desktop() / SHORTCUT_NAME), 0)


def remove() -> None:
    try:
        (desktop() / SHORTCUT_NAME).unlink()
    except FileNotFoundError:
        pass


if __name__ == "__main__":
    if len(sys.argv) != 2 or sys.argv[1] not in ("create", "remove"):
        print(__doc__)
        sys.exit(2)
    create() if sys.argv[1] == "create" else remove()
''')

    # 평소 실행 — pythonw로 콘솔 없이
    write_text(APP_DIR / "NOAH 대시보드.vbs", '''Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
appDir = fso.GetParentFolderName(WScript.ScriptFullName)
sh.CurrentDirectory = appDir
sh.Run """" & appDir & "\\python\\pythonw.exe"" ""_run_dashboard.py""", 0, False
''')

    # 진단용 — 콘솔에 오류가 보이게
    write_text(APP_DIR / "NOAH 대시보드.bat", '''@echo off
chcp 65001 >nul
title NOAH 대시보드 (진단 모드)
cd /d "%~dp0"
python\\python.exe _run_dashboard.py
echo.
echo 창이 닫히면 위 메시지를 확인하세요.
pause
''')

    # 데이터 파일 다시 지정 — 파일 대화상자로 noah_data.db를 고른다 (기동기 --setup).
    # 예전에는 메모장으로 ini를 열어 경로를 손으로 적게 했다 — 긴 OneDrive 경로를 틀리게
    # 적어도 알 길이 없었다. 지금은 고른 파일을 검사하고 나서 기록한다.
    # pythonw를 start로 띄우고 바로 끝낸다 — 대화상자 뒤에 검은 창이 남지 않게.
    write_text(APP_DIR / "설정.bat", '''@echo off
cd /d "%~dp0"
start "" "python\\pythonw.exe" "_run_dashboard.py" --setup
''')

    write_text(APP_DIR / "제거.bat", f'''@echo off
chcp 65001 >nul
title NOAH 대시보드 제거
set "TARGET=%LOCALAPPDATA%\\{INSTALL_DIR_NAME}"

if /i "%~1"=="GO" goto :run

echo.
echo  NOAH 대시보드 제거
echo  ----------------------------------------
echo  다음 폴더를 삭제합니다: %TARGET%
echo  (noah_data.db 등 데이터 파일은 삭제되지 않습니다)
echo.
choice /c YN /n /m "  제거하시겠습니까? [Y/N] "
if errorlevel 2 exit /b 0

copy /y "%~f0" "%TEMP%\\noah_dash_uninstall.bat" >nul
start "" "%TEMP%\\noah_dash_uninstall.bat" GO
exit

:run
cd /d "%TEMP%"
ping -n 2 127.0.0.1 >nul
rem 바로가기 먼저 — 삭제에 폴더 안의 python이 필요하다 (실패해도 계속)
"%TARGET%\\python\\python.exe" -B "%TARGET%\\_make_shortcut.py" remove >nul 2>&1
rd /s /q "%TARGET%" 2>nul
if exist "%TARGET%" (
    echo  [오류] 일부 파일을 지우지 못했습니다.
    echo  대시보드가 실행 중이면 브라우저 탭과 창을 닫고 다시 실행하세요.
    pause
    exit /b 1
)
echo.
echo  제거되었습니다.
pause
exit /b 0
''')

    # 설치 — LocalAppData로 복사 + 바탕화면 바로가기
    #   /XF noah_config.ini : 업데이트 때 사용자가 지정한 DB 경로를 보존한다.
    write_text(BUILD_ROOT / "설치.bat", f'''@echo off
chcp 65001 >nul
title NOAH 대시보드 설치
set "TARGET=%LOCALAPPDATA%\\{INSTALL_DIR_NAME}"

echo.
echo  NOAH 대시보드 설치  (v{version})
echo  ----------------------------------------
echo  설치 위치: %TARGET%
echo.
echo  복사 중입니다. 1~2분 걸립니다...
echo.

robocopy "%~dp0app" "%TARGET%" /MIR /XF noah_config.ini /R:1 /W:1 /NFL /NDL /NJH /NJS /NP >nul
if %ERRORLEVEL% GEQ 8 (
    echo  [오류] 파일 복사에 실패했습니다.
    echo  대시보드가 실행 중이면 닫고 다시 실행하세요.
    pause
    exit /b 1
)

"%TARGET%\\python\\python.exe" -B "%TARGET%\\_make_shortcut.py" create
if %ERRORLEVEL% NEQ 0 (
    echo  [경고] 바탕화면 바로가기를 만들지 못했습니다.
    echo  설치 폴더의 "NOAH 대시보드.vbs" 로 직접 실행할 수 있습니다.
)

echo.
echo  설치가 끝났습니다.
echo  바탕화면의 [NOAH 대시보드] 아이콘으로 실행하세요.
echo.
pause
''')

    write_text(BUILD_ROOT / "README.txt", f'''NOAH 대시보드 — 설치 안내  (v{version})
================================

[설치]
  1. 이 폴더의 "설치.bat" 을 더블클릭하세요.
  2. 바탕화면에 [NOAH 대시보드] 아이콘이 생깁니다.
  3. 아이콘을 실행하면 기본 브라우저에 대시보드가 열립니다.

[준비물]
  담당자가 공유한 NOAH ACTUATION 폴더를 내 OneDrive에 추가해 두세요.
    공유 메일의 링크(또는 OneDrive 웹 → [공유됨])로 폴더를 열고
    [내 파일에 바로가기 추가]를 누르면 됩니다.

[처음 실행할 때]
  대시보드가 OneDrive에서 데이터 파일(noah_data.db)을 스스로 찾아
  "데이터 파일을 찾았습니다" 창을 띄웁니다. 경로를 확인하고 [예]를 누르세요.
  다음부터는 묻지 않고 바로 열립니다.

  ※ 못 찾았다는 창이 뜨면 [확인]을 눌러 noah_data.db 파일을 직접 고르세요.
  ※ 다른 파일로 바꾸려면 설치 폴더의 "설정.bat" 을 실행하세요.
     (공유 폴더가 옮겨져 파일이 사라지면 다음 실행 때 자동으로 다시 찾습니다)

[데이터는 언제 갱신되나요]
  담당자가 갱신하면 OneDrive가 각자 PC로 내려보냅니다.
  대시보드는 켤 때마다 그 시점의 파일을 읽고, 화면 위쪽에
  "데이터 기준" 시각을 표시합니다. 그 시각이 오늘이 아니면
  아직 동기화 중이거나 담당자가 아직 갱신하지 않은 것입니다.

[종료]
  브라우저 탭을 닫아도 서버는 남습니다.
  작업 표시줄에서 완전히 끝내려면 로그아웃하거나 PC를 재시작하세요.
  (설치 폴더의 "NOAH 대시보드.bat" 으로 켰다면 그 검은 창을 닫으면 됩니다.)

[버전 확인]
  설치 폴더의 BUILD_INFO.txt 첫 줄에 버전이 있습니다 (v{version}).
  문의하실 때 이 버전을 알려주시면 빠르게 확인할 수 있습니다.

[업데이트]
  새 zip을 받아 "설치.bat" 을 다시 실행하면 됩니다.
  지정해 둔 데이터 파일 위치(noah_config.ini)는 그대로 유지됩니다.

[제거]
  설치 폴더(%LOCALAPPDATA%\\{INSTALL_DIR_NAME})의 "제거.bat" 을 실행하세요.

[문제가 생기면]
  설치 폴더의 "NOAH 대시보드.bat" 을 실행하면 검은 창에 오류 메시지가
  표시됩니다. 그 내용을 담당자에게 전달해 주세요.
''')
    print("  설치.bat / 제거.bat / 설정.bat / README.txt / 런처 2종 / 기동기")


def verify() -> None:
    """배포 전 스모크 — 여기서 걸러야 받는 사람이 안 겪는다"""
    print("\n  [검증] 런타임 import + pyarrow 데이터 경로...")
    # pyarrow를 크게 잘라냈다. streamlit이 표를 그릴 때 쓰는 경로
    # (pandas → Arrow Table → IPC 직렬화, + _compute)를 실제로 태워서 증명한다.
    # 단순 import만으로는 잘라낸 컴포넌트가 지연 로딩될 때 터지는 것을 못 잡는다.
    result = subprocess.run(
        [str(PYTHON_DIR / "python.exe"), "-B", "-c",
         "import streamlit, plotly, pandas as pd, pyarrow as pa, pyarrow.compute as pc\n"
         "from po_generator.config import DB_FILE\n"
         "from po_generator.db_schema import get_sync_metadata, SYNC_LOG_CHANGE_TYPES\n"
         "df = pd.DataFrame({'a': [1, 2, 3], 'b': ['x', 'y', 'z']})\n"
         "t = pa.Table.from_pandas(df)\n"
         "assert pc.sum(t['a']).as_py() == 6\n"
         "sink = pa.BufferOutputStream()\n"
         "with pa.ipc.new_stream(sink, t.schema) as w:\n"
         "    w.write_table(t)\n"
         "assert len(sink.getvalue()) > 0\n"
         "print('  OK  streamlit', streamlit.__version__, '| plotly', plotly.__version__,\n"
         "      '| pandas', pd.__version__, '| pyarrow', pa.__version__, 'IPC 왕복')\n"],
        cwd=str(APP_DIR),
        env=verify_env(),
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    print(result.stdout.rstrip() or result.stderr.rstrip())
    if result.returncode != 0:
        raise RuntimeError("런타임 검증 실패 — 트리밍이 과했는지 확인하세요.")

    # 진짜 검증: dashboard.py를 **실제 데이터로** 페이지마다 실행하고, 서버도 실제로 띄운다.
    # import만으로는 "쿼리가 도는가 / 서버가 뜨는가"를 못 본다.
    print("  [검증] 기동기 + 페이지 실행(AppTest) + streamlit 기동 (~1분)...")
    with _verify_data_config() as (note, has_db):
        if note:
            print(f"  {note}")
        _verify_launcher(has_db)
        _verify_pages(has_db)
        _verify_serves()


# dashboard.py를 실제로 실행한다 — 페이지마다, 그리고 테마 전환까지 (AppTest = 브라우저 없는 세션).
# 서버를 띄워 "/"를 받는 것만으로는 스크립트가 돌지 않는다 — 정적 index.html이 올 뿐이고 스크립트는
# 브라우저가 웹소켓으로 붙어야 돈다. 그 검증만 있던 넉 달(2026-07-31~11-30) 동안 배포판은 첫 화면부터
# 죽어 있었다(트리밍이 plotly 테마 JSON까지 지웠다).
# 로더 실패는 예외가 아니라 '일부 데이터 로드 실패' 경고 배너로 뜨므로 그것도 실패로 친다.
PAGE_PROBE = """\
from pathlib import Path
from streamlit.testing.v1 import AppTest

def problems(at):
    out = [f"예외 {e.message}" for e in at.exception]
    out += [f"로드 실패 {w.value}" for w in at.warning
            if str(w.value).startswith("일부 데이터 로드 실패")]
    return out

def page_radio(at):
    return next(r for r in at.sidebar.radio if r.label == "페이지")

at = AppTest.from_file(str(Path("dashboard.py").resolve()), default_timeout=300)
at.run()
failed = [f"[첫 화면] {p}" for p in problems(at)]
if not failed:
    pages = list(page_radio(at).options)
    for page in pages:
        page_radio(at).set_value(page).run()
        failed += [f"[{page}] {p}" for p in problems(at)]
    at.toggle(key="theme_toggle").set_value(True).run()
    failed += [f"[테마 전환] {p}" for p in problems(at)]
if failed:
    raise SystemExit("\\n      ".join(["dashboard.py 실행 실패:", *failed]))
print(f"  OK  페이지 {len(pages)}개 + 테마 전환 — 예외·로드 실패 없음")
"""


def _verify_pages(has_db: bool) -> None:
    """dashboard.py를 페이지마다 실행 — 트리밍이 지연 로딩되는 파일을 지웠는지 여기서 드러난다"""
    if not has_db:
        # DB가 없으면 dashboard.py는 '데이터베이스 파일이 없습니다'만 그리고 끝난다 — 통과가 의미 없다
        print("  [주의] DB 사본이 없어 페이지 실행을 건너뜁니다 — 배포 전에 DB가 있는 PC에서 빌드하세요")
        return
    result = subprocess.run(
        [str(PYTHON_DIR / "python.exe"), "-B", "-c", PAGE_PROBE],
        cwd=str(APP_DIR),
        env=verify_env(),
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    if result.returncode != 0:
        tail = "\n      ".join((result.stderr or result.stdout).strip().splitlines()[-15:])
        raise RuntimeError(f"dashboard.py 페이지 실행 실패 — 받는 사람 화면이 이렇게 죽습니다:\n      {tail}")
    print(result.stdout.rstrip())


def _verify_launcher(has_db: bool) -> None:
    """기동기가 트리밍된 런타임에서 도는가 — 파일 대화상자 모듈 + 데이터 파일 판정

    대화상자는 띄울 수 없으니(빌드가 멈춘다) 쓰는 모듈이 남아 있는지만 본다. pywin32의
    `pythonwin/`은 잘라냈다 — win32gui가 거기로 옮겨 가면 '설정.bat'이 받는 사람 PC에서만 죽는다.
    OneDrive 탐색 건수는 빌드한 PC 기준이라 참고로만 찍는다.
    """
    check_db = (
        "problem = launcher.db_problem(Path(DB_FILE))\n"
        "assert problem is None, problem\n" if has_db else ""
    )
    result = subprocess.run(
        [str(PYTHON_DIR / "python.exe"), "-B", "-c",
         "from pathlib import Path\n"
         "import pywintypes, win32con, win32gui\n"
         "assert callable(win32gui.GetOpenFileNameW)\n"
         "import _run_dashboard as launcher\n"
         "from po_generator.config import DB_FILE\n"
         f"{check_db}"
         "found = launcher.find_candidates()\n"
         "print('  OK  기동기 — 파일 대화상자 모듈 · 데이터 파일 판정 | OneDrive 탐색', len(found), '개')\n"],
        cwd=str(APP_DIR),
        env=verify_env(),
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    print(result.stdout.rstrip() or result.stderr.rstrip())
    if result.returncode != 0:
        raise RuntimeError("기동기 검증 실패 — 설정.bat·첫 실행 탐색이 받는 사람 PC에서 죽습니다.")


@contextlib.contextmanager
def _verify_data_config():
    """검증 동안만 APP_DIR에 noah_config.ini를 두고 실제 DB **사본**을 가리킨다

    사본을 쓰는 이유: dashboard.py는 열 때 `ensure_so_change_ack_table()`로 DDL을
    실행한다. 빌드가 운영 DB에 쓰기를 하는 일은 없어야 한다.
    ini를 지우는 이유: 빌드한 사람의 경로가 배포 zip에 실려 나가면, 받는 사람이
    남의 PC 경로를 바라본다 (user_settings.py를 EXCLUDE하는 것과 같은 이유).
    ini가 없어야 받는 사람의 첫 실행에 기동기가 OneDrive를 찾는다.

    Yields:
        (안내 문구, 실제 DB 사본을 가리키는지)
    """
    ini = APP_DIR / "noah_config.ini"
    data_dir = BUILD_ROOT / "_verify_data"
    try:
        from po_generator.config import DB_FILE as real_db
        if Path(real_db).exists():
            data_dir.mkdir(parents=True, exist_ok=True)
            shutil.copy2(real_db, data_dir / "noah_data.db")
            write_text(ini, f"[paths]\ndata_folder = {data_dir}\n")
            yield (f"실제 DB 사본으로 검증 ({Path(real_db).stat().st_size / 1024 / 1024:.0f} MB)",
                   True)
        else:
            yield ("[주의] noah_data.db가 없어 빈 DB로 검증합니다 — 쿼리 경로는 미검증", False)
    finally:
        ini.unlink(missing_ok=True)
        shutil.rmtree(data_dir, ignore_errors=True)


def _verify_serves() -> None:
    """streamlit 서버가 실제로 뜨는가 — health와 페이지 응답을 확인하고 반드시 종료시킨다

    **스크립트 실행은 여기서 증명되지 않는다** — 브라우저 없이 받는 "/"는 정적 페이지다.
    dashboard.py 실행은 _verify_pages(AppTest)가 본다. 여기는 AppTest가 건너뛰는 서버 쪽
    (포트 바인딩·tornado·프런트엔드 정적 파일)을 본다.
    """
    import socket
    import time
    import urllib.error
    import urllib.request

    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        port = int(s.getsockname()[1])

    proc = subprocess.Popen(
        [str(PYTHON_DIR / "python.exe"), "-B", "-m", "streamlit", "run", "dashboard.py",
         "--server.port", str(port), "--server.address", "127.0.0.1",
         "--server.headless", "true", "--browser.gatherUsageStats", "false"],
        cwd=str(APP_DIR), env=verify_env(),
        stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        text=True, encoding="utf-8", errors="replace",
    )
    try:
        healthy = False
        for _ in range(80):  # 최대 40초
            if proc.poll() is not None:
                break
            try:
                with urllib.request.urlopen(f"http://127.0.0.1:{port}/_stcore/health",
                                            timeout=1) as resp:
                    if resp.status == 200:
                        healthy = True
                        break
            except (urllib.error.URLError, OSError):
                time.sleep(0.5)

        if not healthy:
            raise RuntimeError("streamlit 서버가 응답하지 않습니다 — 위 로그를 확인하세요.")

        # 정적 페이지가 오는지(프런트엔드 번들 트리밍 사고)와, 서버 로그의 Traceback(서버 쪽 예외)만 본다
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/", timeout=10) as resp:
            if resp.status != 200:
                raise RuntimeError(f"대시보드 페이지 응답 {resp.status}")
        time.sleep(3)
        print(f"  OK  포트 {port} health 200 + 페이지 200")
    finally:
        proc.terminate()
        try:
            out = proc.communicate(timeout=15)[0] or ""
        except subprocess.TimeoutExpired:
            proc.kill()
            out = proc.communicate()[0] or ""

    if "Traceback" in out:
        tail = "\n      ".join(out.strip().splitlines()[-15:])
        raise RuntimeError(f"dashboard.py 실행 중 예외가 발생했습니다:\n      {tail}")


def build() -> int:
    version = compute_version()
    print(f"  빌드 버전: {version}")

    step("빌드 폴더 준비")
    prepare(BUILD_ROOT, APP_DIR)

    step("Python 런타임")
    install_runtime(RUNTIME_URL, RUNTIME_TAG, BUILD_ROOT, PYTHON_DIR)

    step("패키지 설치 + 버전 대조 (3~5분)")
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
    print("    3. noah_data.db 가 들어 있는 OneDrive 폴더를 공유해 둘 것")
    print()
    return 0


if __name__ == "__main__":
    sys.exit(build())
