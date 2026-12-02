"""대시보드 배포판 빌드 — 조용히 틀리는 것들

빌드를 돌리지 않고 검사한다 (실제 빌드는 런타임 내려받기 포함 10분짜리다).
여기서 잡고 싶은 것은 **배포판에서만 드러나는 어긋남**이다:

  - dashboard.py가 쓰는 것이 배포에 안 담기는 것 (import·sql 파일)
  - 빌드한 사람의 경로가 zip에 섞여 나가는 것
  - 재현성 약속(핀 고정)이 조용히 깨지는 것

가장 중요한 건 `test_dashboard_imports_are_packaged`다. dashboard.py에 새 import를
넣고 배포 목록에 안 넣으면, 개발 PC에서는 멀쩡한데 받는 사람 PC에서만 죽는다.
예전 빌드가 정확히 그 형태로 4개월 동안 깨져 있었다.
"""

from __future__ import annotations

import ast
import importlib.util
from pathlib import Path

import pytest

import noah_gui  # 프로젝트 루트를 sys.path에 올리기 위한 앵커 (test_noah_gui와 동일)

PROJECT_ROOT = Path(noah_gui.__file__).resolve().parent
DIST_DIR = PROJECT_ROOT / "dashboard_dist"


def _load_build_module():
    """dashboard_dist/build_portable_dashboard.py 로드 (패키지가 아니라 경로로 연다)

    모듈 레벨은 상수 정의뿐이라 임포트 부작용이 없다.
    """
    path = DIST_DIR / "build_portable_dashboard.py"
    spec = importlib.util.spec_from_file_location("_build_dashboard_probe", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _toplevel_imports(py: Path) -> set[str]:
    """모듈 최상위에서 import하는 최상위 패키지명"""
    tree = ast.parse(py.read_text(encoding="utf-8"))
    names: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            names.update(a.name.split(".")[0] for a in node.names)
        elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
            names.add(node.module.split(".")[0])
    return names


# === 배포 목록 ↔ 실제 사용 ==================================================

def test_dashboard_imports_are_packaged():
    """dashboard.py가 최상위에서 import하는 서드파티가 전부 핀에 있는가

    표준 라이브러리와 동봉 소스(po_generator)는 제외한다.
    """
    build = _load_build_module()
    pins = build.parse_pins((DIST_DIR / "requirements.txt").read_text(encoding="utf-8"))

    import sys
    stdlib = sys.stdlib_module_names
    bundled = {"po_generator"}
    # import 이름 → 배포 패키지 이름이 다른 것들
    alias = {"dateutil": "python-dateutil", "PIL": "pillow", "win32com": "pywin32"}

    third_party = _toplevel_imports(PROJECT_ROOT / "dashboard.py") - stdlib - bundled
    missing = [m for m in third_party if build.canon(alias.get(m, m)) not in pins]
    assert not missing, (
        f"dashboard.py가 쓰는데 배포 핀에 없음: {missing} — "
        "받는 사람 PC에서 대시보드가 아예 안 뜹니다."
    )


def test_packaged_sql_covers_what_dashboard_reads():
    """dashboard.py가 읽는 .sql 파일이 sql/ 에 실제로 있는가

    배포는 sql/ 폴더를 통째로 담으므로, 원본에 있으면 배포에도 있다.
    """
    source = (PROJECT_ROOT / "dashboard.py").read_text(encoding="utf-8")
    referenced = {name for name in ("order_book.sql",) if name in source}
    assert referenced, "dashboard.py가 읽는 sql 파일을 찾지 못했습니다 (테스트가 낡았을 수 있음)"
    for name in referenced:
        assert (PROJECT_ROOT / "sql" / name).exists(), f"sql/{name} 없음"


def test_po_generator_entrypoints_stay_light():
    """대시보드가 쓰는 po_generator 경로가 무거운 의존성을 끌지 않는가

    패키지 __init__이 excel_generator를 eager import 하던 시절에는
    `from po_generator.config import DB_FILE` 한 줄에 pandas·openpyxl·xlwings가
    딸려왔다. 그 상태로 되돌아가면 대시보드 배포판이 Excel 라이브러리 없이는
    뜨지 못한다 — 그런데 그건 배포해 보기 전에는 드러나지 않는다.
    """
    heavy = {"pandas", "openpyxl", "xlwings", "win32com", "numpy"}
    for rel in ("po_generator/__init__.py", "po_generator/config.py",
                "po_generator/db_schema.py", "po_generator/snapshot.py",
                "po_generator/onedrive.py"):
        found = _toplevel_imports(PROJECT_ROOT / rel) & heavy
        assert not found, (
            f"{rel}가 {found}를 최상위에서 import합니다 — "
            "대시보드 배포판이 이 패키지를 싣게 됩니다."
        )


def test_integrity_does_not_pull_excel_libs():
    """대시보드가 쓰는 `integrity`가 Excel 라이브러리를 **간접으로도** 끌지 않는가

    integrity는 pandas를 쓰므로(배포판에 있다) 위 테스트의 무거운 목록에 넣을 수 없다.
    대신 실제로 import해 보고 sys.modules를 본다 — 최상위 import만 보면 integrity가
    부르는 config 너머로 openpyxl이 딸려오는 것을 못 잡는다.
    """
    import subprocess
    import sys

    probe = (
        "import sys, po_generator.integrity; "
        "print(','.join(m for m in ('openpyxl', 'xlwings', 'win32com') if m in sys.modules))"
    )
    out = subprocess.run([sys.executable, "-c", probe], cwd=PROJECT_ROOT,
                         capture_output=True, text=True, check=True).stdout.strip()
    assert not out, f"po_generator.integrity를 import하면 {out}가 딸려온다 — 대시보드 배포판에 없다"


# === 기동기 (첫 실행 데이터 파일 탐색 · 설정.bat) ===========================

LAUNCHER_SOURCES = ("dashboard_dist/_run_dashboard.py", "po_generator/onedrive.py")


@pytest.mark.parametrize("rel", LAUNCHER_SOURCES)
def test_launcher_runs_without_tkinter(rel):
    """배포판은 tkinter를 잘라냈다 — 기동기·탐색이 그걸 쓰면 받는 사람 PC에서만 안 뜬다"""
    build = _load_build_module()
    assert "Lib/tkinter" in build.TRIM_DIRS  # 전제가 바뀌면 이 테스트를 다시 볼 것
    assert "tkinter" not in _toplevel_imports(PROJECT_ROOT / rel)


def test_launcher_imports_are_packaged():
    """기동기가 쓰는 서드파티(파일 대화상자 = pywin32)가 핀에 있는가 — 함수 안 import까지"""
    import sys

    build = _load_build_module()
    pins = build.parse_pins((DIST_DIR / "requirements.txt").read_text(encoding="utf-8"))
    pywin32 = {"win32gui", "win32con", "pywintypes"}
    used = _toplevel_imports(DIST_DIR / "_run_dashboard.py") - sys.stdlib_module_names
    used -= {"po_generator"}
    missing = [m for m in used if build.canon("pywin32" if m in pywin32 else m) not in pins]
    assert not missing, f"기동기가 쓰는데 배포 핀에 없음: {missing}"


@pytest.fixture
def launchers(tmp_path, monkeypatch):
    """create_launchers()를 임시 폴더에 돌린 결과 — 실제 빌드 폴더(%TEMP%)는 건드리지 않는다"""
    build = _load_build_module()
    monkeypatch.setattr(build, "BUILD_ROOT", tmp_path)
    monkeypatch.setattr(build, "APP_DIR", tmp_path / "app")
    (tmp_path / "app").mkdir()
    build.create_launchers("test")
    return build, tmp_path


def test_scripts_the_launchers_call_are_shipped(launchers):
    """바로가기·진단·설정 스크립트가 부르는 .py가 배포에 실제로 담기는가

    기동기는 문자열로 찍지 않고 dashboard_dist/의 파일을 복사한다(DIST_FILES) — 이름이
    어긋나면 아이콘을 눌러도 아무 일도 안 일어난다(pythonw라 오류도 안 보인다).
    """
    import re

    build, root = launchers
    shipped = set(build.DIST_FILES) | {"_make_shortcut.py"}  # 후자는 create_launchers가 쓴다
    for name in build.DIST_FILES:
        assert (DIST_DIR / name).is_file(), f"dashboard_dist/{name} 없음"
    for script in ("NOAH 대시보드.vbs", "NOAH 대시보드.bat", "설정.bat"):
        called = set(re.findall(r"(\w+\.py)", (root / "app" / script).read_text(encoding="utf-8")))
        assert called, f"{script}가 부르는 스크립트를 못 찾았습니다 (테스트가 낡았을 수 있음)"
        assert called <= shipped, f"{script}가 배포에 없는 {called - shipped}를 부른다"


def test_setup_bat_picks_the_file_instead_of_notepad(launchers):
    """설정은 파일 대화상자로 고르고 검사한다 — 메모장에 긴 OneDrive 경로를 손으로 적지 않게"""
    _, root = launchers
    text = (root / "app" / "설정.bat").read_text(encoding="utf-8")
    assert '"_run_dashboard.py" --setup' in text
    assert "pythonw.exe" in text  # 대화상자 뒤에 검은 창이 남지 않게
    assert "notepad" not in text


def test_install_keeps_chosen_data_file(launchers):
    """업데이트(설치.bat 재실행)가 고른 데이터 파일 위치(ini)를 지우면 매번 다시 묻는다"""
    _, root = launchers
    assert "/XF noah_config.ini" in (root / "설치.bat").read_text(encoding="utf-8")


# === 재현성 / 유출 방지 =====================================================

def test_requirements_pins_direct_deps():
    """전부 핀이고 직접 의존성을 담는가 (transitive 전수는 빌드가 3자 대조로 강제)"""
    build = _load_build_module()
    req = (DIST_DIR / "requirements.txt").read_text(encoding="utf-8")
    pins = build.parse_pins(req)  # 범위 지정이 섞이면 여기서 ValueError
    assert {"streamlit", "plotly", "pandas", "pywin32"} <= set(pins)


def test_excel_libs_are_not_shipped():
    """대시보드는 Excel을 건드리지 않는다 — 다시 들어오면 알아채야 한다"""
    build = _load_build_module()
    pins = build.parse_pins((DIST_DIR / "requirements.txt").read_text(encoding="utf-8"))
    assert "xlwings" not in pins
    assert "openpyxl" not in pins


def test_user_settings_is_excluded():
    """빌드한 사람의 OneDrive 경로가 배포판에 실려 나가면 안 된다"""
    build = _load_build_module()
    assert "user_settings.py" in build.EXCLUDE_FILES


def test_build_root_is_outside_project():
    """빌드는 %TEMP%에서 — 프로젝트는 OneDrive 안이라 런타임이 통째로 동기화된다"""
    build = _load_build_module()
    assert PROJECT_ROOT not in build.BUILD_ROOT.parents


def test_build_root_differs_from_cli_dist():
    """두 배포판을 연달아 빌드해도 서로의 작업 폴더를 지우지 않아야 한다"""
    dash = _load_build_module()
    spec = importlib.util.spec_from_file_location(
        "_build_gui_probe", PROJECT_ROOT / "cli_dist" / "build_portable_gui.py")
    gui = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(gui)
    assert dash.BUILD_ROOT != gui.BUILD_ROOT
    assert dash.ZIP_PATH != gui.ZIP_PATH


# === 트리밍 안전장치 ========================================================

def test_streamlit_frontend_is_not_trimmed():
    """streamlit/static은 프런트엔드 번들 그 자체다 — 지우면 빈 화면이 된다"""
    build = _load_build_module()
    patterns = [*build.TRIM_GLOBS, *build.TRIM_DIRS]
    assert not [p for p in patterns if "streamlit" in p]


def test_pyarrow_compute_is_kept():
    """streamlit이 pyarrow.compute를 로드한다 (실측) — arrow_compute.dll은 남겨야 한다"""
    build = _load_build_module()
    patterns = [*build.TRIM_GLOBS, *build.TRIM_DIRS]
    for kept in ("arrow_compute", "arrow.dll", "arrow_python"):
        assert not [p for p in patterns if kept in p], f"{kept}를 지우면 표가 안 그려집니다"


def test_plotly_templates_survive_trimming(tmp_path):
    """테마 JSON(package_data/templates)은 남고 큰 번들만 지워지는가 — 실제 트리밍 함수로

    `pio.templates.default = "plotly"/"plotly_dark"`가 이 JSON을 읽는다. package_data를 폴더째
    지웠던 판은 첫 화면부터 FileNotFoundError로 죽었다 (2026-07-31~11-30, 브라우저에서 실측).
    """
    build = _load_build_module()
    site = tmp_path / "Lib" / "site-packages"
    package_data = site / "plotly" / "package_data"
    keep = [package_data / "templates" / "plotly.json",
            package_data / "templates" / "plotly_dark.json",
            site / "streamlit" / "static" / "index.html"]
    drop = [package_data / "plotly.min.js", package_data / "widgetbundle.js",
            package_data / "datasets" / "iris.csv.gz"]
    for path in keep + drop:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(b"x")

    build.trim_runtime(tmp_path, build.TRIM_GLOBS, build.TRIM_DIRS)

    assert [p for p in keep if not p.exists()] == []
    assert [p for p in drop if p.exists()] == []


def test_verify_runs_the_dashboard_pages():
    """verify가 dashboard.py를 실제로 실행하는가 — 서버를 띄워 "/"를 받는 것은 실행이 아니다

    그리고 검증 스크립트가 붙잡는 손잡이(페이지 라디오 라벨, 테마 토글 key)가 dashboard.py에 있는가 —
    이름이 바뀌면 빌드가 나서야 알게 된다.
    """
    import inspect

    build = _load_build_module()
    assert "_verify_pages(" in inspect.getsource(build.verify)
    assert "AppTest" in build.PAGE_PROBE
    source = (PROJECT_ROOT / "dashboard.py").read_text(encoding="utf-8")
    assert 'st.sidebar.radio("페이지"' in source
    assert 'key="theme_toggle"' in source
    assert "일부 데이터 로드 실패" in source  # 로더 실패 배너 — 검증이 이 문구로 잡는다


@pytest.mark.parametrize("trimmed", ["arrow_flight", "parquet", "arrow_substrait"])
def test_pyarrow_unused_components_are_trimmed(trimmed):
    """안 쓰는 pyarrow 컴포넌트는 실제로 지워지는가 (합쳐서 ~40MB)"""
    build = _load_build_module()
    patterns = [*build.TRIM_GLOBS, *build.TRIM_DIRS]
    assert [p for p in patterns if trimmed in p]
