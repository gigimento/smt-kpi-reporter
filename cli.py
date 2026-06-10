#!/usr/bin/env python
"""
SMT KPI Reporter — CLI entry point.

Usage:
    python cli.py --start 2026-05-18 --end 2026-05-21 --excel report.xlsx --docx report.docx
    python cli.py --health
    python cli.py --last 7
"""

import argparse
import sys
from datetime import datetime, timedelta
from pathlib import Path

from squad_queries import (
    get_oee_summary, get_time_losses, get_operator_activity,
    get_component_tracking, get_program_detail, check_database_health,
    table_exists,
)
from excel_export import export_all
from docx_report import generate_report


def parse_args():
    parser = argparse.ArgumentParser(
        description="SMT KPI Reporter — export production KPIs to Excel/DOCX",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="Examples:\n"
               "  python cli.py --start 2026-05-18 --end 2026-05-21\n"
               "  python cli.py --health\n"
               "  python cli.py --last 7"
    )

    date_group = parser.add_mutually_exclusive_group()
    date_group.add_argument("--start", help="Start date (YYYY-MM-DD)")
    date_group.add_argument("--last", type=int, default=7,
                            help="Number of days to look back (default: 7)")

    parser.add_argument("--end", help="End date (YYYY-MM-DD), default: today")
    parser.add_argument("--excel", help="Output Excel file (.xlsx)")
    parser.add_argument("--docx", help="Output DOCX file (.docx)")
    parser.add_argument("--health", action="store_true", help="Check database health and exit")

    return parser.parse_args()


def main():
    args = parse_args()

    print("=" * 60)
    print("  SMT KPI REPORTER v1.0")
    print("=" * 60)

    if args.health:
        print("\nChecking database health...")
        health = check_database_health()
        print(f"\nStatus: {health['status'].upper()}")
        for table, status in health.get("tables", {}).items():
            print(f"  {table:40} {status}")
        if "oee_rows" in health:
            print(f"\n  V_Custom_OEE_WithCycle: {health['oee_rows']} rows")
        if "decan_rows" in health:
            print(f"  Custom_DecanPdInfoFact: {health['decan_rows']} rows")
        if "oee_date_range" in health:
            print(f"  Date range: {health['oee_date_range']}")
        if health.get("warnings"):
            print("\nWARNINGS:")
            for w in health["warnings"]:
                print(f"  ! {w}")
        return

    today = datetime.now().strftime("%Y-%m-%d")

    if args.start:
        start_date = args.start
    else:
        d = datetime.now() - timedelta(days=args.last)
        start_date = d.strftime("%Y-%m-%d")

    end_date = args.end if args.end else today

    print(f"\nPeriod: {start_date} — {end_date}")
    print()

    if not table_exists("V_Custom_OEE_WithCycle"):
        print("ERROR: V_Custom_OEE_WithCycle does not exist in database.")
        print("Run --health for diagnostics.")
        sys.exit(1)

    print("Loading data from database...")

    print("  [1/5] OEE data...", end=" ")
    sys.stdout.flush()
    oee_df = get_oee_summary(start_date, end_date)
    print(f"{len(oee_df)} rows")

    print("  [2/5] Time losses...", end=" ")
    sys.stdout.flush()
    time_df = get_time_losses(start_date, end_date)
    print(f"{len(time_df)} rows")

    print("  [3/5] Operator activity...", end=" ")
    sys.stdout.flush()
    op_df = get_operator_activity(start_date, end_date)
    print(f"{len(op_df)} rows")

    print("  [4/5] Component tracking...", end=" ")
    sys.stdout.flush()
    comp_df = get_component_tracking(start_date, end_date)
    print(f"{len(comp_df)} rows")

    print("  [5/5] Program detail...", end=" ")
    sys.stdout.flush()
    prog_df = get_program_detail(start_date, end_date)
    print(f"{len(prog_df)} rows")

    print()

    excel_path = args.excel or f"kpi_report_{start_date}_{end_date}.xlsx"
    docx_path = args.docx or f"kpi_report_{start_date}_{end_date}.docx"

    print("Generating Excel report...")
    export_all(oee_df, time_df, op_df, comp_df, prog_df, excel_path)

    print("Generating DOCX report...")
    generate_report(oee_df, comp_df, start_date, end_date, docx_path)

    print("\nDone.")


if __name__ == "__main__":
    main()
