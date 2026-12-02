"""OneDrive 안에서 파일 찾기 — 두 배포판이 같이 쓰는 탐색
==========================================================

문서생성기(`noah_gui`·`setup_data_path`)는 `NOAH_SO_PO_DN.xlsx`를, 대시보드 기동기
(`dashboard_dist/_run_dashboard.py`)는 `noah_data.db`를 찾는다. 규칙이 갈리면 한쪽에서만
찾아지는 일이 생기므로 탐색은 여기 하나다.

동료 PC에서는 담당자가 공유한 폴더를 OneDrive 웹에서 [내 파일에 바로가기 추가]하면
OneDrive 루트 바로 아래에 생긴다(`OneDrive - Rotork plc\\NOAH ACTUATION\\...`). 얕은 곳부터
훑는 BFS가 그것을 먼저 만난다. 담당자 PC는 `바탕 화면\\업무\\NOAH ACTUATION` — 깊이 3.

**시간·깊이 제한이 핵심이다.** 회사 PC의 OneDrive 트리를 제한 없이 훑으면 분 단위로 멈춘다.
Files On-Demand 자리표시자는 이름만 보므로(`iterdir`·`is_file`) 내려받아지지 않는다.

표준 라이브러리만 쓴다 — 대시보드 배포판은 tkinter를 잘라냈고, 이 모듈은 거기서도 돈다
(`tests/test_dashboard_dist.py`가 감시).
"""

from __future__ import annotations

import time
from collections import deque
from pathlib import Path


def onedrive_roots(home: Path | None = None) -> list[Path]:
    """사용자 폴더 바로 아래의 OneDrive 루트들 (`OneDrive`, `OneDrive - Rotork plc` …)"""
    home = home if home is not None else Path.home()
    try:
        return sorted(d for d in home.iterdir()
                      if d.is_dir() and d.name.lower().startswith("onedrive"))
    except OSError:
        return []


def find_files(name: str, *, timeout: float, max_depth: int,
               limit: int | None = None, roots: list[Path] | None = None) -> list[Path]:
    """OneDrive 루트들에서 `name`(대소문자 무시)인 파일 — 찾은 순서(얕은 곳부터)대로

    limit에 닿거나 시간이 다하면 그때까지 찾은 것을 준다. 사본이 여럿일 수 있다
    (실측 2026-09-14: `문서\\`에 낡은 사본) — 무엇을 쓸지는 호출부가 정한다.
    """
    deadline = time.monotonic() + timeout
    target = name.lower()
    found: list[Path] = []

    queue: deque[tuple[Path, int]] = deque(
        (r, 0) for r in (roots if roots is not None else onedrive_roots()))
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
                if depth < max_depth and item.is_dir():
                    queue.append((item, depth + 1))
        except OSError:  # PermissionError 포함 — 못 여는 폴더는 건너뛴다
            continue
    return found
