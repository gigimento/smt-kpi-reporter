import pandas as pd
import numpy as np
from config import OEE_TARGETS, OP_CODE_MAP


def calculate_oee_metrics(df: pd.DataFrame) -> dict:
    if df.empty:
        return {
            "availability": 0, "performance": 0, "quality": 0, "oee": 0,
            "total_boards": 0, "total_output": 0, "total_ng": 0,
            "defect_ppm": 0, "total_errors": 0,
        }

    for col in df.columns:
        try:
            if df[col].dtype.name == "object":
                df[col] = pd.to_numeric(df[col])
        except (ValueError, TypeError, KeyError):
            pass

    total_run = float(df["RunSec"].sum())
    total_stop = float(df["StopSec"].sum())
    total_ng = int(df.get("HeadPartNg", pd.Series([0])).sum())
    total_boards = int(df.get("TotalBoard", pd.Series([0])).sum())
    total_output = int(df.get("WorkedPcb", pd.Series([0])).sum())
    total_errors = int(df.get("HeadError", pd.Series([0])).sum())

    availability = total_run / (total_run + total_stop) if (total_run + total_stop) > 0 else 0

    if "IdealCycleSec" in df.columns and df["IdealCycleSec"].notna().any():
        theoretical = float((df["TotalBoard"].astype(float) * df["IdealCycleSec"].fillna(df.get("PeakBuildSecPerBoard", 0)).astype(float)).sum())
    else:
        theoretical = float((df["TotalBoard"].astype(float) * df.get("PeakBuildSecPerBoard", 0).astype(float)).sum())
    performance = min(theoretical / total_run, 1.0) if total_run > 0 and theoretical > 0 else 0

    if "Quality" in df.columns and df["Quality"].notna().any():
        quality = float(df["Quality"].astype(float).mean())
    else:
        total_parts = total_boards * df.get("TotalPlaceCount", pd.Series([1])).mean() if total_boards > 0 else 0
        quality = max(0, 1 - (total_ng / max(total_parts, 1)))

    oee = availability * performance * quality

    defect_ppm = int((total_ng / max(total_output, 1)) * 1_000_000) if total_ng > 0 else 0

    return {
        "availability": round(availability * 100, 2),
        "performance": round(performance * 100, 2),
        "quality": round(quality * 100, 2),
        "oee": round(oee * 100, 2),
        "total_boards": int(total_boards),
        "total_output": int(total_output),
        "defect_ppm": defect_ppm,
        "total_ng": int(total_ng),
    }


def daily_oee_summary(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()

    results = []
    for shift_date, grp in df.groupby("ShiftDate"):
        metrics = calculate_oee_metrics(grp)
        metrics["ShiftDate"] = shift_date
        results.append(metrics)

    result_df = pd.DataFrame(results)
    result_df = result_df.sort_values("ShiftDate")
    return result_df


def per_machine_oee(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()

    results = []
    for (shift_date, machine), grp in df.groupby(["ShiftDate", "MachineNm"]):
        metrics = calculate_oee_metrics(grp)
        metrics["ShiftDate"] = shift_date
        metrics["MachineNm"] = machine
        results.append(metrics)

    return pd.DataFrame(results).sort_values(["ShiftDate", "MachineNm"])


def detect_carry_over(comp_df: pd.DataFrame) -> pd.DataFrame:
    if comp_df.empty or "PartNo" not in comp_df.columns:
        return pd.DataFrame()

    comp_df = comp_df.copy()
    comp_df["InstallDate"] = pd.to_datetime(comp_df["ReelInstallDt"]).dt.date

    daily_parts = (
        comp_df.groupby(["InstallDate", "PartNo", "FeederSlot", "Machine"])
        .agg({"ReelCd": "count", "FeederCd": "nunique"})
        .reset_index()
    )

    if daily_parts.empty:
        return pd.DataFrame()

    daily_parts = daily_parts.sort_values(["PartNo", "FeederSlot", "InstallDate"])
    daily_parts["DayRank"] = daily_parts.groupby(["PartNo", "FeederSlot"])["InstallDate"].rank(method="dense")
    daily_parts["CarryOverDays"] = daily_parts.groupby(["PartNo", "FeederSlot"])["DayRank"].transform("count")

    carry = daily_parts[daily_parts["CarryOverDays"] > 1].copy()
    carry["Risk"] = carry["CarryOverDays"].apply(
        lambda x: "CRITICAL" if x >= 3 else ("HIGH RISK" if x >= 2 else "MONITOR")
    )
    return carry.sort_values("CarryOverDays", ascending=False)


def aggregate_operator_activity(op_df: pd.DataFrame) -> pd.DataFrame:
    if op_df.empty:
        return pd.DataFrame()

    op_df = op_df.copy()
    op_df["OpName"] = op_df["EqpOpCd"].astype(str).map(OP_CODE_MAP).fillna("Unknown")

    daily = (
        op_df.groupby(["ActionDate", "UserId", "UserFullName", "UserRole"])
        .agg(
            TotalActions=("EqpOpCd", "count"),
            UniqueMachines=("Machine", "nunique"),
            FeederChanges=("EqpOpCd", lambda x: (x.astype(str) == "3").sum()),
            Logins=("EqpOpCd", lambda x: (x.astype(str) == "1").sum()),
            Logouts=("EqpOpCd", lambda x: (x.astype(str) == "2").sum()),
            ScanActions=("EqpOpCd", lambda x: (x.astype(str) == "6").sum()),
            TechActions=("EqpOpCd", lambda x: (x.astype(str).isin(["7", "8", "33"])).sum()),
            AdminActions=("EqpOpCd", lambda x: (x.astype(str).isin(["31", "32"])).sum()),
        )
        .reset_index()
    )

    daily["ActiveHours"] = daily["TotalActions"] / 10
    daily = daily.sort_values(["ActionDate", "TotalActions"], ascending=[True, False])
    return daily


def per_user_machine_breakdown(op_df: pd.DataFrame) -> pd.DataFrame:
    if op_df.empty:
        return pd.DataFrame()

    op_df = op_df.copy()
    op_df["OpName"] = op_df["EqpOpCd"].astype(str).map(OP_CODE_MAP).fillna("Unknown")

    breakdown = (
        op_df.groupby(["UserId", "UserFullName", "UserRole", "Machine", "OpName"])
        .agg(
            ActionCount=("EqpOpCd", "count"),
            LastAction=("ActionTimestamp", "max"),
        )
        .reset_index()
    )

    breakdown = breakdown.sort_values(["UserId", "Machine", "ActionCount"], ascending=[True, True, False])
    return breakdown


def time_losses_pivot(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()

    pivot = (
        df.groupby("ShiftDate")
        .agg(
            EntryWaitSec=("EntryWaitSec", "sum"),
            ExitWaitSec=("ExitWaitSec", "sum"),
            StopSec=("StopSec", "sum"),
            TransferSec=("TransferSec", "sum"),
            RunSec=("RunSec", "sum"),
        )
        .reset_index()
        .sort_values("ShiftDate")
    )
    return pivot


def calculate_target_status(value: float, metric: str) -> str:
    targets = {
        "availability": (90, 80),
        "performance": (95, 85),
        "quality": (99.5, 99.0),
        "oee": (85, 65),
    }
    if metric not in targets:
        return "unknown"

    target, critical = targets[metric]
    if value >= target:
        return "ACHIEVED"
    elif value >= critical:
        return "WARNING"
    else:
        return "CRITICAL"
