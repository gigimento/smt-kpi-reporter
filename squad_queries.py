import pyodbc
import pandas as pd
from config import CONN_STR_TEMPLATE, detect_odbc_driver, SQL_SERVER, SQL_DATABASE


def get_connection():
    driver = detect_odbc_driver()
    cs = CONN_STR_TEMPLATE.format(driver=driver, server=SQL_SERVER, db=SQL_DATABASE)
    return pyodbc.connect(cs, timeout=10, autocommit=True)


def _run(query: str, params: tuple = None) -> pd.DataFrame:
    conn = None
    try:
        conn = get_connection()
        cursor = conn.cursor()
        if params:
            cursor.execute(query, params)
        else:
            cursor.execute(query)

        columns = [c[0] for c in cursor.description] if cursor.description else []
        rows = cursor.fetchall()

        if not columns:
            return pd.DataFrame()

        data = [tuple(r) for r in rows]
        return pd.DataFrame(data, columns=columns)

    except Exception as e:
        print(f"  [WARN] SQL query failed: {e}")
        return pd.DataFrame()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def get_oee_summary(start_date: str, end_date: str) -> pd.DataFrame:
    return _run("""
        SELECT
            ShiftDate,
            LineCd,
            MachineNm,
            BaseProgramNm,
            TotalBoard,
            WorkedPcb,
            RunSec,
            StopSec,
            Availability,
            Performance,
            Quality,
            OEE,
            HeadPartNg,
            HeadError,
            IdealCycleSec,
            PeakBuildSecPerBoard,
            MeanBuildSecPerBoard
        FROM V_Custom_OEE_WithCycle
        WHERE ShiftDate BETWEEN ? AND ?
        ORDER BY ShiftDate, MachineNm, BaseProgramNm
    """, (start_date, end_date))


def get_time_losses(start_date: str, end_date: str) -> pd.DataFrame:
    return _run("""
        SELECT
            CAST(LogTimestamp AS DATE) AS ShiftDate,
            MachineNm,
            SUM(ISNULL(EntryWaitSec, 0)) AS EntryWaitSec,
            SUM(ISNULL(ExitWaitSec, 0)) AS ExitWaitSec,
            SUM(ISNULL(StopSec, 0)) AS StopSec,
            SUM(ISNULL(TransferSec, 0)) AS TransferSec,
            SUM(ISNULL(RunSec, 0)) AS RunSec,
            SUM(ISNULL(WorkedPcb, 0)) AS WorkedPcb
        FROM Custom_DecanPdInfoFact
        WHERE CAST(LogTimestamp AS DATE) BETWEEN ? AND ?
        GROUP BY CAST(LogTimestamp AS DATE), MachineNm
        ORDER BY ShiftDate, MachineNm
    """, (start_date, end_date))


def get_operator_activity(start_date: str, end_date: str) -> pd.DataFrame:
    return _run("""
        SELECT
            CAST(h.LastLoadDt AS DATE) AS ActionDate,
            h.UserId,
            ISNULL(u.UserNm, h.UserId) AS UserFullName,
            ISNULL(u.SecurityGroupId, 'Unknown') AS UserRole,
            h.EqpOpCd,
            h.EqpNm AS Machine,
            h.LineNm AS Line,
            h.SlotNo,
            h.PartNo,
            h.ReelCd,
            h.FeederCd,
            h.Memo,
            h.LastLoadDt AS ActionTimestamp
        FROM ITS_EqpOpHistory h
        LEFT JOIN SYS_User u ON h.UserId = u.UserId
        WHERE CAST(h.LastLoadDt AS DATE) BETWEEN ? AND ?
        ORDER BY h.LastLoadDt DESC
    """, (start_date, end_date))


def get_component_tracking(start_date: str, end_date: str) -> pd.DataFrame:
    return _run("""
        SELECT
            rc.ReelInstallDt,
            rc.ReelUninstallDt,
            rc.PartNo,
            rc.ReelCd,
            rc.FeederSlot,
            rc.FeederCd,
            rc.EqpCd,
            eq.EqpNm AS Machine,
            r.CurrentCnt,
            r.InitCnt,
            DATEDIFF(MINUTE, rc.ReelInstallDt, ISNULL(rc.ReelUninstallDt, GETDATE())) AS MinutesOnMachine
        FROM ITS_ReelChangeHistory rc
        JOIN LM_Equipment eq ON rc.EqpCd = eq.EqpCd
        LEFT JOIN ITS_Reel r ON rc.ReelCd = r.ReelCd
        WHERE CAST(rc.ReelInstallDt AS DATE) BETWEEN ? AND ?
           OR CAST(rc.ReelUninstallDt AS DATE) BETWEEN ? AND ?
        ORDER BY rc.ReelInstallDt DESC
    """, (start_date, end_date, start_date, end_date))


def get_program_detail(start_date: str, end_date: str) -> pd.DataFrame:
    return _run("""
        SELECT
            ShiftDate,
            LineCd,
            MachineNm,
            BaseProgramNm,
            COUNT(*) AS RunCount,
            SUM(TotalBoard) AS TotalBoards,
            SUM(WorkedPcb) AS TotalOutput,
            SUM(RunSec) AS TotalRunSec,
            SUM(StopSec) AS TotalStopSec,
            AVG(MeanBuildSecPerBoard) AS AvgCycleTimeSec,
            SUM(HeadPartNg) AS TotalNG,
            SUM(HeadError) AS TotalErrors
        FROM V_Custom_OEE_WithCycle
        WHERE ShiftDate BETWEEN ? AND ?
        GROUP BY ShiftDate, LineCd, MachineNm, BaseProgramNm
        ORDER BY ShiftDate, MachineNm, TotalBoards DESC
    """, (start_date, end_date))


def table_exists(table_name: str) -> bool:
    conn = None
    try:
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute(
            "SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES "
            "WHERE TABLE_NAME = ? AND TABLE_SCHEMA = 'dbo'",
            (table_name,)
        )
        return cursor.fetchone()[0] > 0
    except Exception:
        return False
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def check_database_health() -> dict:
    result = {"status": "ok", "tables": {}, "warnings": []}
    required = [
        "V_Custom_OEE_WithCycle",
        "Custom_DecanPdInfoFact",
        "ITS_EqpOpHistory",
        "ITS_ReelChangeHistory",
        "LM_Equipment",
        "SYS_User",
        "ITS_Reel",
    ]
    for t in required:
        exists = table_exists(t)
        result["tables"][t] = "OK" if exists else "MISSING"
        if not exists:
            result["warnings"].append(f"Table {t} does not exist")
            result["status"] = "warning"

    conn = None
    try:
        conn = get_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT COUNT(*) FROM V_Custom_OEE_WithCycle")
        result["oee_rows"] = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM Custom_DecanPdInfoFact")
        result["decan_rows"] = cursor.fetchone()[0]

        cursor.execute("SELECT MIN(ShiftDate), MAX(ShiftDate) FROM V_Custom_OEE_WithCycle")
        r = cursor.fetchone()
        result["oee_date_range"] = f"{r[0]} - {r[1]}" if r[0] else "No data"

    except Exception as e:
        result["warnings"].append(f"Health check failed: {e}")
        result["status"] = "error"
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass

    return result
