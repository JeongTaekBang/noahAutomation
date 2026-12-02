"""
Order Book 스냅샷 엔진
=====================

월별 마감(스냅샷)을 통해 Start를 고정하고,
소급 변경분을 Variance로 자동 감지합니다.
"""

from __future__ import annotations

import re
import sqlite3
import logging
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from po_generator.config import DB_FILE
from po_generator.db_schema import create_snapshot_tables

logger = logging.getLogger(__name__)

# order_book.sql의 이벤트 기반 CTE (os_grouped까지)
# 특정 period의 결과를 누적 SUM 패턴으로 추출
#
# Output 귀속월/금액과 환율 재평가분(Value_FX_amount)은 `v_dn_revenue`/`v_dn_by_month`
# 뷰가 단일 정의한다 (po_generator/db_schema.py). 금액 롤링은 `Input − Output + FX`로
# 계산해야 선적월 환율 재환산 도입 전과 같은 Ending이 나온다.
_ORDER_BOOK_BASE_SQL = """
WITH
so_combined AS (
    SELECT
        SO_ID, [Customer name], [Customer PO], [Item name], [OS name],
        CAST([Line item] AS INTEGER) AS [Line item],
        CAST([Item qty] AS REAL) AS [Item qty],
        ROUND(CAST([Sales amount] AS REAL)) AS [Sales amount KRW],
        Period, [AX Period], [Model code], Sector,
        [Business registration number], [Industry code],
        COALESCE([Expected delivery date], '') AS [Expected delivery date], '국내' AS 구분
    FROM so_domestic
    WHERE COALESCE(Status, '') NOT IN ('Cancelled', 'Hold')
      AND Period IS NOT NULL AND TRIM(Period) != ''
    UNION ALL
    SELECT
        SO_ID, [Customer name], [Customer PO], [Item name], [OS name],
        CAST([Line item] AS INTEGER),
        CAST([Item qty] AS REAL),
        ROUND(CAST([Sales amount KRW] AS REAL)),
        Period, [AX Period], [Model code], Sector,
        [Business registration number], [Industry code],
        COALESCE([Expected delivery date], '') AS [Expected delivery date], '해외'
    FROM so_export
    WHERE COALESCE(Status, '') NOT IN ('Cancelled', 'Hold')
      AND Period IS NOT NULL AND TRIM(Period) != ''
),
events_line_item AS (
    SELECT s.SO_ID, s.[Customer name], s.[Customer PO], s.[Item name],
        s.[OS name], s.[Line item], s.[Item qty], s.[Sales amount KRW],
        s.Period AS 등록Period, s.[AX Period], s.[Model code],
        s.Sector, s.[Business registration number], s.[Industry code],
        s.[Expected delivery date], s.구분,
        s.Period AS event_period,
        s.[Item qty] AS Value_Input_qty, s.[Sales amount KRW] AS Value_Input_amount,
        0 AS Value_Output_qty, 0 AS Value_Output_amount, 0 AS Value_FX_amount
    FROM so_combined s
    UNION ALL
    SELECT dm.SO_ID,
        COALESCE(s.[Customer name], NULLIF(dm.dn_cust, '0'), 'UNKNOWN') AS [Customer name],
        COALESCE(s.[Customer PO], NULLIF(dm.dn_po, '0'), '')    AS [Customer PO],
        COALESCE(s.[Item name], dm.dn_item, '')                 AS [Item name],
        COALESCE(s.[OS name], dm.dn_item, 'UNKNOWN')            AS [OS name],
        dm.[Line item],
        COALESCE(s.[Item qty], 0)               AS [Item qty],
        COALESCE(s.[Sales amount KRW], 0)       AS [Sales amount KRW],
        COALESCE(s.Period, '')  AS 등록Period,
        COALESCE(s.[AX Period], '')             AS [AX Period],
        COALESCE(s.[Model code], '')            AS [Model code],
        COALESCE(s.Sector, '')                  AS Sector,
        COALESCE(s.[Business registration number], NULLIF(dm.dn_brn, '0'), '') AS [Business registration number],
        COALESCE(s.[Industry code], '')         AS [Industry code],
        COALESCE(s.[Expected delivery date], '') AS [Expected delivery date],
        COALESCE(s.구분, dm.dn_market, '')      AS 구분,
        dm.매출월, 0, 0, dm.Output_qty, dm.Output_amount, dm.Output_fx
    FROM v_dn_by_month dm
    LEFT JOIN so_combined s ON dm.SO_ID = s.SO_ID AND dm.[Line item] = s.[Line item]
),
os_grouped AS (
    SELECT SO_ID, [OS name], [Expected delivery date], event_period AS Period,
        MIN([Customer name]) AS [Customer name], MIN([Customer PO]) AS [Customer PO],
        MIN([Item name]) AS [Item name], MIN(구분) AS 구분, MIN(등록Period) AS 등록Period,
        MIN(Sector) AS Sector,
        MIN([Business registration number]) AS [Business registration number],
        MIN([Industry code]) AS [Industry code],
        GROUP_CONCAT(DISTINCT [AX Period]) AS [AX Period],
        GROUP_CONCAT(DISTINCT [Model code]) AS [Model code],
        SUM(Value_Input_qty) AS Value_Input_qty, SUM(Value_Input_amount) AS Value_Input_amount,
        SUM(Value_Output_qty) AS Value_Output_qty, SUM(Value_Output_amount) AS Value_Output_amount,
        SUM(Value_FX_amount) AS Value_FX_amount
    FROM events_line_item
    GROUP BY SO_ID, [OS name], [Expected delivery date], event_period
)
"""


def _validate_period_format(period: str) -> bool:
    """yyyy-MM 형식 검증"""
    return bool(re.match(r'^\d{4}-(0[1-9]|1[0-2])$', period))


def _next_period(period: str) -> str:
    """다음 월 반환 (yyyy-MM → yyyy-MM)"""
    year = int(period[:4])
    month = int(period[5:7])
    if month == 12:
        return f"{year + 1:04d}-01"
    return f"{year:04d}-{month + 1:02d}"


def _prev_period(period: str) -> str:
    """이전 월 반환"""
    year = int(period[:4])
    month = int(period[5:7])
    if month == 1:
        return f"{year - 1:04d}-12"
    return f"{year:04d}-{month - 1:02d}"


def _missing_os_name_lines(conn: sqlite3.Connection, period: str) -> list[tuple]:
    """마감에 들어갈 SO 라인 중 OS name이 빈 것 — (구분, SO_ID, Line item, Item name)

    OS name은 `ob_snapshot`의 키(NOT NULL)라 빈 채로 마감하면 SQL 오류(`NOT NULL constraint
    failed`)로 죽는데, 그 메시지로는 어느 주문인지 알 수 없다 (2026-12-02 실측: 11월 마감이
    `SOO-2026-0348` 두 라인 때문에 막혔다). 'UNKNOWN'으로 메워 마감하지도 않는다 — 나중에
    채우면 키가 옮겨가 다음 달에 가짜 Variance(이 키 −, 새 키 +)가 생긴다.
    범위는 `so_combined`(취소·보류 제외)에서 마감월까지 등록한 라인 — 마감이 읽는 범위 그대로다.
    """
    return conn.execute(_ORDER_BOOK_BASE_SQL + """
        SELECT 구분, SO_ID, [Line item], [Item name]
        FROM so_combined
        WHERE Period <= ? AND ([OS name] IS NULL OR TRIM([OS name]) = '')
        ORDER BY 구분, SO_ID, [Line item]
    """, (period,)).fetchall()


def _missing_os_name_message(rows: list[tuple], limit: int = 20) -> str:
    lines = [f"OS name이 빈 SO 라인 {len(rows)}건 — Order Book 키라 마감할 수 없습니다.",
             "엑셀에서 OS name을 채우고 DB Sync 후 다시 마감하세요:"]
    for market, so_id, line, item in rows[:limit]:
        item = str(item or '')
        if len(item) > 40:
            item = item[:40] + '…'
        lines.append(f"    SO_{market} {so_id} L{line}  {item}")
    if len(rows) > limit:
        lines.append(f"    … 외 {len(rows) - limit}건")
    return "\n".join(lines)


@dataclass
class SnapshotResult:
    """스냅샷 결과"""
    period: str
    success: bool
    message: str
    row_count: int = 0
    variance_rows: int = 0  # Variance != 0인 행 수


class SnapshotEngine:
    """Order Book 스냅샷 엔진 — 월별 마감/Variance 추적"""

    def __init__(self, db_path: Path | None = None):
        self.db_path = db_path or DB_FILE

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        conn.execute('PRAGMA journal_mode=WAL')
        return conn

    def take_snapshot(self, period: str, note: str = '') -> SnapshotResult:
        """월 마감 스냅샷 생성

        1. period 형식 검증
        2. 순차 마감 검증 (이전 period가 마감되었는지)
        3. 롤링 order_book으로 해당 period 결과 추출
        4. Variance 계산 (이전 스냅샷 대비 소급 변경분)
        5. ob_snapshot + ob_snapshot_meta 저장
        """
        if not _validate_period_format(period):
            return SnapshotResult(period, False, f"잘못된 형식: '{period}' (yyyy-MM 필요)")

        conn = self._connect()
        try:
            create_snapshot_tables(conn)

            # 이미 마감된 period인지 확인
            if self.is_period_closed(period, conn):
                return SnapshotResult(period, False, f"'{period}'는 이미 마감되었습니다")

            # 순차 마감 검증
            last_closed = self.get_last_closed_period(conn)
            if last_closed is not None:
                expected_next = _next_period(last_closed)
                if period != expected_next:
                    return SnapshotResult(
                        period, False,
                        f"순차 마감 필요: 마지막 마감='{last_closed}', "
                        f"다음 마감 가능='{expected_next}'"
                    )

            # OS name은 스냅샷 키다 — 빈 SO 라인이 있으면 마감하지 않는다
            missing = _missing_os_name_lines(conn, period)
            if missing:
                return SnapshotResult(period, False, _missing_os_name_message(missing))

            now_iso = datetime.now().isoformat()

            # 데이터 품질: 출하됐으나 KRW 금액(Total Sales KRW)이 공란인 해외 DN 라인은
            # Output 금액이 0으로 잡혀 마감 스냅샷에 phantom backlog(수량0·금액잔존)로 동결됨.
            # 마감 전 경고로 surface (금액 보정 없이 0 처리하지 않음).
            try:
                _dq = conn.execute(
                    "SELECT COUNT(*) FROM dn_export "
                    "WHERE [선적일] IS NOT NULL AND TRIM(COALESCE([선적일], '')) != '' "
                    "  AND TRIM(COALESCE([Total Sales KRW], '')) = ''"
                ).fetchone()[0]
                if _dq:
                    logger.warning(
                        "출하됐으나 'Total Sales KRW' 미입력인 해외 DN %d건 — 마감 시 출하금액이 "
                        "0으로 동결되어 phantom backlog 발생 가능, 해당 라인 KRW 확인 필요", _dq,
                    )
            except sqlite3.Error:
                pass

            # 이벤트 누적 계산으로 해당 period 시점 결과 추출
            rolling_sql = _ORDER_BOOK_BASE_SQL + """,
                target(p) AS (SELECT ?)
                SELECT
                    og.SO_ID, og.[OS name], og.[Expected delivery date],
                    MIN(og.[Customer name]) AS [Customer name],
                    MIN(og.[Item name]) AS [Item name],
                    MIN(og.구분) AS 구분,
                    MIN(og.등록Period) AS 등록Period,
                    MIN(og.Sector) AS Sector,
                    GROUP_CONCAT(DISTINCT og.[AX Period]) AS [AX Period],
                    GROUP_CONCAT(DISTINCT og.[Model code]) AS [Model code],
                    SUM(CASE WHEN og.Period = t.p THEN og.Value_Input_qty ELSE 0 END) AS Value_Input_qty,
                    SUM(CASE WHEN og.Period = t.p THEN og.Value_Input_amount ELSE 0 END) AS Value_Input_amount,
                    SUM(CASE WHEN og.Period = t.p THEN og.Value_Output_qty ELSE 0 END) AS Value_Output_qty,
                    SUM(CASE WHEN og.Period = t.p THEN og.Value_Output_amount ELSE 0 END) AS Value_Output_amount,
                    SUM(CASE WHEN og.Period = t.p THEN og.Value_FX_amount ELSE 0 END) AS Value_FX_amount,
                    SUM(CASE WHEN og.Period < t.p THEN og.Value_Input_qty - og.Value_Output_qty ELSE 0 END) AS Value_Start_qty,
                    SUM(CASE WHEN og.Period < t.p THEN og.Value_Input_amount - og.Value_Output_amount + og.Value_FX_amount ELSE 0 END) AS Value_Start_amount,
                    SUM(og.Value_Input_qty - og.Value_Output_qty) AS Value_Ending_qty,
                    SUM(og.Value_Input_amount - og.Value_Output_amount + og.Value_FX_amount) AS Value_Ending_amount
                FROM os_grouped og, target t
                WHERE og.Period <= t.p
                GROUP BY og.SO_ID, og.[OS name], og.[Expected delivery date]
                HAVING ABS(SUM(og.Value_Input_qty - og.Value_Output_qty)) > 0.001
                    OR ABS(SUM(og.Value_Input_amount - og.Value_Output_amount + og.Value_FX_amount)) > 0.5
                    OR SUM(CASE WHEN og.Period = t.p THEN og.Value_Input_qty + og.Value_Output_qty ELSE 0 END) > 0
            """
            rows = conn.execute(rolling_sql, (period,)).fetchall()

            if not rows:
                return SnapshotResult(period, False, f"'{period}'에 해당하는 Order Book 데이터가 없습니다")

            # Variance 계산
            variance_map: dict[tuple, tuple[float, float]] = {}  # (SO_ID, OS name, EDD) → (var_qty, var_amt)
            variance_count = 0

            if last_closed is not None:
                # 현재 raw 데이터로 이전 마감 period를 재계산 (누적 SUM)
                recalc_sql = _ORDER_BOOK_BASE_SQL + """,
                    target(p) AS (SELECT ?)
                    SELECT
                        og.SO_ID, og.[OS name], og.[Expected delivery date],
                        SUM(og.Value_Input_qty - og.Value_Output_qty) AS Value_Ending_qty,
                        SUM(og.Value_Input_amount - og.Value_Output_amount + og.Value_FX_amount) AS Value_Ending_amount
                    FROM os_grouped og, target t
                    WHERE og.Period <= t.p
                    GROUP BY og.SO_ID, og.[OS name], og.[Expected delivery date]
                """
                recalc_rows = conn.execute(recalc_sql, (last_closed,)).fetchall()
                recalc_map = {
                    (r['SO_ID'], r['OS name'], r['Expected delivery date'] or ''):
                    (r['Value_Ending_qty'] or 0, r['Value_Ending_amount'] or 0)
                    for r in recalc_rows
                }

                # 이전 스냅샷의 Ending 조회
                snap_rows = conn.execute("""
                    SELECT SO_ID, [OS name], [Expected delivery date],
                           ending_qty, ending_amount
                    FROM ob_snapshot
                    WHERE snapshot_period = ?
                """, (last_closed,)).fetchall()
                snap_map = {
                    (r['SO_ID'], r['OS name'], r['Expected delivery date'] or ''):
                    (r['ending_qty'] or 0, r['ending_amount'] or 0)
                    for r in snap_rows
                }

                # Variance = recalc_ending - snap_ending (모든 키 합집합)
                all_keys = set(recalc_map.keys()) | set(snap_map.keys())
                for key in all_keys:
                    recalc_qty, recalc_amt = recalc_map.get(key, (0, 0))
                    snap_qty, snap_amt = snap_map.get(key, (0, 0))
                    var_qty = recalc_qty - snap_qty
                    var_amt = recalc_amt - snap_amt
                    if abs(var_qty) > 0.001 or abs(var_amt) > 0.5:
                        variance_map[key] = (var_qty, var_amt)
                        variance_count += 1

            # ob_snapshot에 INSERT
            rolling_keys: set[tuple] = set()
            for r in rows:
                key = (r['SO_ID'], r['OS name'], r['Expected delivery date'] or '')
                rolling_keys.add(key)
                var_qty, var_amt = variance_map.get(key, (0, 0))

                # Variance를 반영한 Ending 계산
                # Start = 이전 스냅샷 ending (또는 롤링 Start)
                # Ending = Start + Input + Variance - Output
                # Variance = 환율 재평가분(당월 Output에 대한) + 소급 변경분 — AX처럼 한 컬럼에 합산
                start_qty = r['Value_Start_qty'] or 0
                start_amt = r['Value_Start_amount'] or 0
                input_qty = r['Value_Input_qty'] or 0
                input_amt = r['Value_Input_amount'] or 0
                output_qty = r['Value_Output_qty'] or 0
                output_amt = r['Value_Output_amount'] or 0
                fx_amt = r['Value_FX_amount'] or 0
                if abs(fx_amt) > 0.5 and key not in variance_map:
                    variance_count += 1  # 환율 재평가만으로 Variance가 생긴 행
                var_amt += fx_amt

                if last_closed is not None:
                    # Start는 이전 스냅샷의 ending으로 고정
                    snap_ending = snap_map.get(key, (0, 0))
                    start_qty = snap_ending[0]
                    start_amt = snap_ending[1]
                    ending_qty = start_qty + input_qty + var_qty - output_qty
                    ending_amt = start_amt + input_amt + var_amt - output_amt
                else:
                    # 첫 스냅샷: 롤링 결과 그대로 (Start/Ending 모두 환율 재평가 반영됨)
                    ending_qty = r['Value_Ending_qty'] or 0
                    ending_amt = r['Value_Ending_amount'] or 0

                conn.execute("""
                    INSERT OR REPLACE INTO ob_snapshot (
                        snapshot_period, SO_ID, [OS name], [Expected delivery date],
                        ending_qty, ending_amount, start_qty, start_amount,
                        input_qty, input_amount, output_qty, output_amount,
                        variance_qty, variance_amount,
                        customer_name, item_name, 구분, 등록Period,
                        [AX Period], [Model code], Sector, snapshot_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    period, r['SO_ID'], r['OS name'], r['Expected delivery date'] or '',
                    ending_qty, ending_amt, start_qty, start_amt,
                    input_qty, input_amt, output_qty, output_amt,
                    var_qty, var_amt,
                    r['Customer name'], r['Item name'], r['구분'], r['등록Period'],
                    r['AX Period'], r['Model code'], r['Sector'], now_iso,
                ))

            # 퇴장 행: 전월 스냅샷에 있지만 rolling 결과에 없는 그룹
            # 소급 변경으로 Ending=0이 되어 HAVING 필터에서 제외된 건
            # Start=전월Ending, Variance=소급변경분, Ending≈0 으로 기록
            if last_closed is not None:
                exited_keys = set(snap_map.keys()) - rolling_keys
                for key in exited_keys:
                    snap_qty, snap_amt = snap_map[key]
                    if abs(snap_qty) < 0.001 and abs(snap_amt) < 0.5:
                        continue  # 전월 Ending도 0이면 스킵

                    recalc_qty, recalc_amt = recalc_map.get(key, (0, 0))
                    var_qty = recalc_qty - snap_qty
                    var_amt = recalc_amt - snap_amt
                    ending_qty = snap_qty + var_qty  # = recalc_qty (≈0)
                    ending_amt = snap_amt + var_amt  # = recalc_amt (≈0)

                    # 전월 스냅샷에서 메타데이터 가져오기
                    meta_row = conn.execute("""
                        SELECT customer_name, item_name, 구분, 등록Period,
                               [AX Period], [Model code], Sector
                        FROM ob_snapshot
                        WHERE snapshot_period = ? AND SO_ID = ?
                          AND [OS name] = ? AND [Expected delivery date] = ?
                    """, (last_closed, key[0], key[1], key[2])).fetchone()

                    conn.execute("""
                        INSERT OR REPLACE INTO ob_snapshot (
                            snapshot_period, SO_ID, [OS name], [Expected delivery date],
                            ending_qty, ending_amount, start_qty, start_amount,
                            input_qty, input_amount, output_qty, output_amount,
                            variance_qty, variance_amount,
                            customer_name, item_name, 구분, 등록Period,
                            [AX Period], [Model code], Sector, snapshot_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        period, key[0], key[1], key[2],
                        ending_qty, ending_amt, snap_qty, snap_amt,
                        0, 0, 0, 0,
                        var_qty, var_amt,
                        meta_row['customer_name'] if meta_row else None,
                        meta_row['item_name'] if meta_row else None,
                        meta_row['구분'] if meta_row else None,
                        meta_row['등록Period'] if meta_row else None,
                        meta_row['AX Period'] if meta_row else None,
                        meta_row['Model code'] if meta_row else None,
                        meta_row['Sector'] if meta_row else None,
                        now_iso,
                    ))
                    variance_count += 1

            # ob_snapshot_meta에 INSERT
            conn.execute("""
                INSERT OR REPLACE INTO ob_snapshot_meta (period, closed_at, note, is_active)
                VALUES (?, ?, ?, 1)
            """, (period, now_iso, note or None))

            conn.commit()

            msg = f"'{period}' 마감 완료 ({len(rows)}건)"
            if variance_count > 0:
                msg += f", Variance 감지 {variance_count}건"

            return SnapshotResult(period, True, msg, len(rows), variance_count)

        except Exception as e:
            conn.rollback()
            logger.error("스냅샷 실패: %s", e)
            return SnapshotResult(period, False, f"스냅샷 실패: {e}")
        finally:
            conn.close()

    def undo_snapshot(self, period: str) -> SnapshotResult:
        """최신 마감 취소 (최신 활성 마감만 가능)"""
        if not _validate_period_format(period):
            return SnapshotResult(period, False, f"잘못된 형식: '{period}' (yyyy-MM 필요)")

        conn = self._connect()
        try:
            create_snapshot_tables(conn)

            # 해당 period가 활성 마감인지 확인
            if not self.is_period_closed(period, conn):
                return SnapshotResult(period, False, f"'{period}'는 마감되지 않았습니다")

            # 최신 마감인지 확인
            last_closed = self.get_last_closed_period(conn)
            if last_closed != period:
                return SnapshotResult(
                    period, False,
                    f"최신 마감만 취소 가능합니다 (최신: '{last_closed}')"
                )

            # 스냅샷 데이터 삭제
            cursor = conn.execute(
                "DELETE FROM ob_snapshot WHERE snapshot_period = ?", (period,)
            )
            deleted = cursor.rowcount

            # 메타 비활성화
            conn.execute(
                "UPDATE ob_snapshot_meta SET is_active = 0 WHERE period = ?", (period,)
            )

            conn.commit()
            return SnapshotResult(period, True, f"'{period}' 마감 취소 완료 ({deleted}건 삭제)")

        except Exception as e:
            conn.rollback()
            logger.error("마감 취소 실패: %s", e)
            return SnapshotResult(period, False, f"마감 취소 실패: {e}")
        finally:
            conn.close()

    def list_snapshots(self) -> list[dict]:
        """마감 현황 조회 (Start/Input/Output/Variance/Ending 합계 포함)"""
        conn = self._connect()
        try:
            create_snapshot_tables(conn)
            rows = conn.execute("""
                SELECT m.period, m.closed_at, m.note, m.is_active,
                       COUNT(s.SO_ID) AS row_count,
                       COALESCE(SUM(s.start_amount), 0) AS total_start,
                       COALESCE(SUM(s.input_amount), 0) AS total_input,
                       COALESCE(SUM(s.output_amount), 0) AS total_output,
                       COALESCE(SUM(s.variance_amount), 0) AS total_variance,
                       COALESCE(SUM(s.ending_amount), 0) AS total_ending,
                       SUM(CASE WHEN ABS(s.variance_amount) > 0.5 THEN 1 ELSE 0 END) AS variance_rows
                FROM ob_snapshot_meta m
                LEFT JOIN ob_snapshot s ON m.period = s.snapshot_period
                GROUP BY m.period, m.closed_at, m.note, m.is_active
                ORDER BY m.period
            """).fetchall()

            return [dict(r) for r in rows]
        finally:
            conn.close()

    def get_last_closed_period(self, conn: sqlite3.Connection | None = None) -> str | None:
        """마지막 활성 마감 period 조회"""
        close_conn = conn is None
        if close_conn:
            conn = self._connect()
            create_snapshot_tables(conn)
        try:
            row = conn.execute("""
                SELECT MAX(period) AS last_period
                FROM ob_snapshot_meta
                WHERE is_active = 1
            """).fetchone()
            return row['last_period'] if row else None
        finally:
            if close_conn:
                conn.close()

    def is_period_closed(self, period: str, conn: sqlite3.Connection | None = None) -> bool:
        """해당 period가 활성 마감인지 확인"""
        close_conn = conn is None
        if close_conn:
            conn = self._connect()
            create_snapshot_tables(conn)
        try:
            row = conn.execute("""
                SELECT 1 FROM ob_snapshot_meta
                WHERE period = ? AND is_active = 1
            """, (period,)).fetchone()
            return row is not None
        finally:
            if close_conn:
                conn.close()

    def get_status(self) -> dict:
        """현재 상태 요약"""
        conn = self._connect()
        try:
            create_snapshot_tables(conn)
            last_closed = self.get_last_closed_period(conn)
            next_period = _next_period(last_closed) if last_closed else None

            active_count = conn.execute(
                "SELECT COUNT(*) AS cnt FROM ob_snapshot_meta WHERE is_active = 1"
            ).fetchone()['cnt']

            total_snapshot_rows = conn.execute(
                "SELECT COUNT(*) AS cnt FROM ob_snapshot"
            ).fetchone()['cnt']

            return {
                'last_closed_period': last_closed,
                'next_period': next_period,
                'active_snapshots': active_count,
                'total_snapshot_rows': total_snapshot_rows,
            }
        finally:
            conn.close()


# ═══════════════════════════════════════════════════════════════
# 마감 후 변동 — 스냅샷이 굳은 뒤 원 데이터가 바뀐 만큼 (읽기 전용)
# ═══════════════════════════════════════════════════════════════
#
# 대시보드 '정합성 → 마감 후 변동' 탭의 원본. 마지막 마감 스냅샷과 지금 데이터로 다시 계산한
# 값을 비교한다 — 그 차이는 다음 마감 때 `take_snapshot`이 Variance로 적는다.
#
# `take_snapshot`과 **같은 `_ORDER_BOOK_BASE_SQL`·같은 키·같은 문턱**을 쓰지만 코드를 나눠 쓰지는
# 않는다: 마감 경로는 굳은 값을 쓰는 곳인데 이 기능을 만들 때 스냅샷 테스트가 하나도 없었다.
# 대신 `tests/test_snapshot_drift.py`가 실제로 다음 달을 마감해 두 값이 원 단위로 같은지 본다.
#
# pandas를 쓰지 않는다 — 대시보드 배포판이 이 모듈을 싣는다 (`tests/test_dashboard_dist.py`).

_VARIANCE_QTY_EPS = 0.001   # take_snapshot의 Variance 문턱과 같아야 한다
_VARIANCE_AMT_EPS = 0.5


@dataclass(frozen=True)
class DriftRow:
    """주문(SO) 하나가 마지막 마감 뒤 달라진 만큼. `variance = d_input − d_output + rest`"""
    so_id: str
    market: str          # 국내 / 해외
    customer: str
    snap_ending: float   # 스냅샷이 굳힌 마감월 말 잔고
    live_ending: float   # 지금 데이터로 다시 계산한 마감월 말 잔고
    variance: float      # 다음 마감이 Variance에 소급 변경분으로 적을 금액
    d_input: float       # 마감월 수주(Input)가 달라진 만큼
    d_output: float      # 마감월 매출(Output)이 달라진 만큼
    rest: float          # 그 밖 — 이전 달 변경, 환율 재평가 변화
    variance_qty: float  # 잔고 수량이 달라진 만큼 (다음 마감의 variance_qty)


@dataclass(frozen=True)
class PostCloseDrift:
    period: str                  # 마지막 마감월 (yyyy-MM)
    closed_at: str               # 그 마감 시각 (ISO)
    rows: tuple[DriftRow, ...]   # |variance| 큰 순
    moved_only: int              # 납기·OS name만 바뀌어 키가 옮겨간 주문 수 (금액·수량 순변동 0 — rows에 없다)


def post_close_drift(conn: sqlite3.Connection) -> PostCloseDrift | None:
    """마지막 마감 이후 달라진 것을 주문별로. 마감 기록이 없으면 None.

    `variance`는 `take_snapshot`과 같은 키(SO_ID, OS name, 납기)·같은 문턱으로 구한 뒤 주문으로
    합친다. 납기만 바뀐 주문은 옛 키 −X, 새 키 +X라 합치면 0이 되어 빠진다.
    다음 마감의 Variance **합계와 같지는 않다** — 엔진은 그 달의 환율 재평가분을 같은 컬럼에
    더해 적는다. 여기 값은 그중 소급 변경분이다.

    분해는 마감월 한 달치만 스냅샷에 남아 있어서 가능한 만큼만 한다: 마감월의 수주·매출이
    스냅샷과 달라진 만큼(`d_input`, `d_output`)을 떼고 나머지를 `rest`로 둔다. 해외 건을 마감 뒤
    선적 처리하면 매출은 선적월 환율 재환산액이고 잔고는 수주시점 금액만큼 줄어, 그 차액
    (환율 재평가분)이 `rest`로 온다.

    `variance`가 0인 주문도 나열한다 — 마감월 숫자는 스냅샷과 다르다. 이런 줄은 다음 마감에
    아무것도 적히지 않는다: 수주와 매출이 같이 들어온 주문(스냅샷의 그 달 Input·Output만 낡은
    채 남는다), 마감월 환율을 FX 시트에서 고친 해외 건(`d_output`과 `rest`가 같은 값).

    알려진 한계: 마감월에 0·음수 수량으로 상쇄된 키는 `take_snapshot`의 HAVING에 걸려 스냅샷에
    없다 — 변경이 없어도 `d_input = d_output ≠ 0`으로 보일 수 있다 (2026-11 실측 0건).
    """
    # 한 번도 마감한 적 없는 DB에는 테이블이 없다. OperationalError로 가리면 안 된다 —
    # DB 잠김도 같은 예외라 '마감 없음'으로 읽힌다.
    if conn.execute("SELECT 1 FROM sqlite_master WHERE type = 'table' "
                    "AND name = 'ob_snapshot_meta'").fetchone() is None:
        return None
    last = conn.execute(
        "SELECT period, closed_at FROM ob_snapshot_meta "
        "WHERE is_active = 1 ORDER BY period DESC LIMIT 1"
    ).fetchone()
    if last is None:
        return None
    period, closed_at = last[0], last[1]

    live = conn.execute(_ORDER_BOOK_BASE_SQL + """,
        target(p) AS (SELECT ?)
        SELECT og.SO_ID, og.[OS name], og.[Expected delivery date],
               MIN(og.[Customer name]), MIN(og.구분),
               SUM(og.Value_Input_qty - og.Value_Output_qty),
               SUM(og.Value_Input_amount - og.Value_Output_amount + og.Value_FX_amount),
               SUM(CASE WHEN og.Period = t.p THEN og.Value_Input_amount ELSE 0 END),
               SUM(CASE WHEN og.Period = t.p THEN og.Value_Output_amount ELSE 0 END)
        FROM os_grouped og, target t
        WHERE og.Period <= t.p
        GROUP BY og.SO_ID, og.[OS name], og.[Expected delivery date]
    """, (period,)).fetchall()
    snap = conn.execute("""
        SELECT SO_ID, [OS name], [Expected delivery date], customer_name, 구분,
               ending_qty, ending_amount, input_amount, output_amount
        FROM ob_snapshot
        WHERE snapshot_period = ?
    """, (period,)).fetchall()

    # 키 → (잔고 수량, 잔고 금액, 마감월 수주, 마감월 매출)
    live_by_key = {(r[0], r[1], r[2] or ''): (r[5] or 0, r[6] or 0, r[7] or 0, r[8] or 0) for r in live}
    snap_by_key = {(r[0], r[1], r[2] or ''): (r[5] or 0, r[6] or 0, r[7] or 0, r[8] or 0) for r in snap}
    # 표시용 — 지금 데이터에 없으면(마감 뒤 삭제·취소) 스냅샷에 남은 것으로
    labels: dict[str, tuple[str, str]] = {}
    for r in snap:
        labels[r[0]] = (r[3] or '', r[4] or '')
    for r in live:
        labels[r[0]] = (r[3] or '', r[4] or '')

    # SO → [스냅샷 잔고, 지금 잔고, variance, d_input, d_output, variance_qty]
    totals: dict[str, list[float]] = {}
    key_moved: set[str] = set()
    zero = (0, 0, 0, 0)
    for key in live_by_key.keys() | snap_by_key.keys():
        live_qty, live_amt, live_in, live_out = live_by_key.get(key, zero)
        snap_qty, snap_amt, snap_in, snap_out = snap_by_key.get(key, zero)
        total = totals.setdefault(key[0], [0.0] * 6)
        total[0] += snap_amt
        total[1] += live_amt
        if (abs(live_qty - snap_qty) > _VARIANCE_QTY_EPS
                or abs(live_amt - snap_amt) > _VARIANCE_AMT_EPS):
            total[2] += live_amt - snap_amt
            total[5] += live_qty - snap_qty
            key_moved.add(key[0])
        total[3] += live_in - snap_in
        total[4] += live_out - snap_out

    rows = []
    for so_id, (snap_end, live_end, variance, d_input, d_output, variance_qty) in totals.items():
        rest = variance - d_input + d_output
        if (max(abs(variance), abs(d_input), abs(d_output), abs(rest)) <= _VARIANCE_AMT_EPS
                and abs(variance_qty) <= _VARIANCE_QTY_EPS):
            continue
        customer, market = labels.get(so_id, ('', ''))
        rows.append(DriftRow(so_id, market, customer, snap_end, live_end,
                             variance, d_input, d_output, rest, variance_qty))
    rows.sort(key=lambda r: (-abs(r.variance), r.so_id))

    listed = {r.so_id for r in rows}
    return PostCloseDrift(period, closed_at, tuple(rows), len(key_moved - listed))
