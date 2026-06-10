from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from config import OEE_TARGETS, MACHINE_NAMES, OP_CODE_MAP
from kpi_engine import (
    calculate_oee_metrics, calculate_target_status, time_losses_pivot,
    detect_carry_over, aggregate_operator_activity, per_user_machine_breakdown
)

# Dark theme palette
BLACK   = "080808"
DEEP    = "0d0d0f"
DARK    = "111114"
GRAY    = "1b1b1f"
MID     = "2a2a2f"
CREAM   = "edede9"
CREAM2  = "d4d4ce"
RED     = "e63030"
RED2    = "ff4444"
CYAN    = "00d9ff"
WHITE   = "f5f5f5"
GREEN   = "10b981"
AMBER   = "f59e0b"

HEADER_FILL = PatternFill(start_color=DEEP, end_color=DEEP, fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color=CREAM)
DATA_FONT = Font(name="Calibri", size=10, color=CREAM)
DATA_FONT_DIM = Font(name="Calibri", size=10, color=CREAM2)
TITLE_FONT = Font(name="Calibri", size=14, bold=True, color=CREAM)
SECTION_FONT = Font(name="Calibri", size=11, bold=True, color=RED)
KPI_FONT = Font(name="Calibri", size=22, bold=True, color=CREAM)
KPI_LABEL_FONT = Font(name="Calibri", size=10, color=CREAM2, bold=True)
WARNING_FILL = PatternFill(start_color="2a1f00", end_color="2a1f00", fill_type="solid")
CRITICAL_FILL = PatternFill(start_color="2a0a0a", end_color="2a0a0a", fill_type="solid")
SUCCESS_FILL = PatternFill(start_color="0a2a14", end_color="0a2a14", fill_type="solid")
DARK_ROW_FILL = PatternFill(start_color=DARK, end_color=DARK, fill_type="solid")
GRAY_ROW_FILL = PatternFill(start_color=GRAY, end_color=GRAY, fill_type="solid")
HEADER_ACCENT_FILL = PatternFill(start_color=RED, end_color=RED, fill_type="solid")
BORDER_COLOR = "2a2a2f"
THIN_BORDER = Border(
    left=Side(style="thin", color=BORDER_COLOR),
    right=Side(style="thin", color=BORDER_COLOR),
    top=Side(style="thin", color=BORDER_COLOR),
    bottom=Side(style="thin", color=BORDER_COLOR),
)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _style_header(ws, row, max_col, accent=False):
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(name="Calibri", size=10, bold=True, color=CREAM)
        cell.fill = HEADER_ACCENT_FILL if accent else HEADER_FILL
        cell.alignment = CENTER
        cell.border = THIN_BORDER


def _style_data(ws, row, max_col, fill=None):
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(name="Calibri", size=10, color=CREAM)
        cell.alignment = CENTER
        cell.border = THIN_BORDER
        if fill:
            cell.fill = fill


def _auto_width(ws, max_col, max_width=55):
    for col in range(1, max_col + 1):
        letter = get_column_letter(col)
        max_len = 0
        for row in ws.iter_rows(min_col=col, max_col=col, values_only=False):
            for cell in row:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[letter].width = min(max_len + 4, max_width)


def _status_fill(value: float, metric: str):
    status = calculate_target_status(value, metric)
    if status == "ACHIEVED":
        return SUCCESS_FILL
    elif status == "WARNING":
        return WARNING_FILL
    else:
        return CRITICAL_FILL


def _alternating_fill(row_idx):
    return GRAY_ROW_FILL if row_idx % 2 == 0 else DARK_ROW_FILL


def _set_dark_bg(ws):
    try:
        ws.sheet_properties.tabColor = RED
    except Exception:
        pass


def export_oee_summary(ws, df: pd.DataFrame):
    ws.title = "KPI_Summary"
    _set_dark_bg(ws)

    ws.cell(row=1, column=1, value="SMT KPI REPORT").font = Font(name="Calibri", size=16, bold=True, color=RED)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=2, column=1, value="").font = DATA_FONT

    if df.empty:
        ws.cell(row=3, column=1, value="No data for the given period.").font = DATA_FONT
        return

    metrics = calculate_oee_metrics(df)

    cards = [
        ("OEE", metrics["oee"], OEE_TARGETS["oee"] * 100, RED),
        ("AVAILABILITY", metrics["availability"], OEE_TARGETS["availability"] * 100, CYAN),
        ("PERFORMANCE", metrics["performance"], OEE_TARGETS["performance"] * 100, AMBER),
        ("QUALITY", metrics["quality"], OEE_TARGETS["quality"] * 100, GREEN),
    ]

    for i, (name, val, target, accent_color) in enumerate(cards):
        col = 1 + (i % 2) * 4
        row = 3 + (i // 2) * 6
        accent_hex = accent_color if isinstance(accent_color, str) else accent_color

        for r in range(row, row + 5):
            for c in range(col, col + 4):
                cell = ws.cell(row=r, column=c)
                cell.fill = PatternFill(start_color=GRAY, end_color=GRAY, fill_type="solid")
                cell.border = THIN_BORDER

        for c in range(col, col + 4):
            ws.cell(row=row, column=c).fill = PatternFill(start_color=accent_hex, end_color=accent_hex, fill_type="solid")

        label_cell = ws.cell(row=row + 1, column=col, value=name)
        label_cell.font = Font(name="Calibri", size=9, bold=True, color=CREAM2)
        label_cell.alignment = Alignment(horizontal="center", vertical="bottom")

        val_cell = ws.cell(row=row + 2, column=col, value=f"{val:.2f}%")
        val_cell.font = Font(name="Calibri", size=24, bold=True, color=accent_hex)
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=row + 2, start_column=col, end_row=row + 2, end_column=col + 3)

        status = calculate_target_status(val, name.lower())
        status_cell = ws.cell(row=row + 3, column=col, value=f"TARGET: {target:.1f}%  //  {status}")
        status_cell.font = Font(name="Calibri", size=9, color=CREAM2)
        status_cell.alignment = Alignment(horizontal="center", vertical="top")

    row = 16
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    ws.cell(row=row, column=1, value="").border = Border(bottom=Side(style="thin", color=BORDER_COLOR))

    row = 18
    ws.cell(row=row, column=1, value="// ADDITIONAL KPI").font = Font(name="Calibri", size=10, bold=True, color=RED)
    extras = [
        ("TOTAL BOARDS", metrics["total_boards"], CYAN),
        ("TOTAL OUTPUT", metrics["total_output"], CYAN),
        ("DEFECT PPM", metrics["defect_ppm"], RED if metrics["defect_ppm"] > 2000 else GREEN),
        ("TOTAL NG", metrics["total_ng"], AMBER),
    ]
    for i, (name, val, accent) in enumerate(extras):
        c = 1 + i * 2
        ws.cell(row=row + 1, column=c, value=f"{int(val):,}")
        ws.cell(row=row + 1, column=c).font = Font(name="Calibri", size=16, bold=True, color=accent)
        ws.cell(row=row + 1, column=c).alignment = CENTER
        ws.cell(row=row + 2, column=c, value=name)
        ws.cell(row=row + 2, column=c).font = Font(name="Calibri", size=9, color=CREAM2)
        ws.cell(row=row + 2, column=c).alignment = CENTER
        if c > 1:
            ws.merge_cells(start_row=row + 1, start_column=c - 1, end_row=row + 1, end_column=c)
            ws.merge_cells(start_row=row + 2, start_column=c - 1, end_row=row + 2, end_column=c)

    _auto_width(ws, 8)


def export_daily_oee(ws, df: pd.DataFrame):
    ws.title = "OEE_Daily"
    _set_dark_bg(ws)
    ws.cell(row=1, column=1, value="// DAILY OEE OVERVIEW").font = Font(name="Calibri", size=14, bold=True, color=RED)
    ws.cell(row=2, column=1, value="").font = DATA_FONT

    if df.empty:
        ws.cell(row=3, column=1, value="No data.").font = DATA_FONT
        return

    from kpi_engine import daily_oee_summary, per_machine_oee

    daily = daily_oee_summary(df)
    if not daily.empty:
        headers = ["Date", "OEE %", "Availability %", "Performance %", "Quality %",
                    "Total Boards", "Output", "Defect PPM", "NG", "Status"]
        for c, h in enumerate(headers, 1):
            ws.cell(row=3, column=c, value=h)
        _style_header(ws, 3, len(headers))

        for i, (_, row) in enumerate(daily.iterrows()):
            r = 4 + i
            ws.cell(row=r, column=1, value=str(row.get("ShiftDate", "")))
            ws.cell(row=r, column=2, value=f'{row.get("oee", 0):.2f}%')
            ws.cell(row=r, column=3, value=f'{row.get("availability", 0):.2f}%')
            ws.cell(row=r, column=4, value=f'{row.get("performance", 0):.2f}%')
            ws.cell(row=r, column=5, value=f'{row.get("quality", 0):.2f}%')
            ws.cell(row=r, column=6, value=row.get("total_boards", 0))
            ws.cell(row=r, column=7, value=row.get("total_output", 0))
            ws.cell(row=r, column=8, value=row.get("defect_ppm", 0))
            ws.cell(row=r, column=9, value=row.get("total_ng", 0))
            status = calculate_target_status(row.get("oee", 0), "oee")
            ws.cell(row=r, column=10, value=status)
            fill = _status_fill(row.get("oee", 0), "oee")
            _style_data(ws, r, len(headers), fill)

        _auto_width(ws, len(headers))

    machine_start = 4 + len(daily) + 2
    ws.cell(row=machine_start, column=1, value="// OEE PER MACHINE").font = Font(name="Calibri", size=11, bold=True, color=CYAN)
    pm = per_machine_oee(df)
    if not pm.empty:
        hdr = ["Date", "Machine", "OEE %", "Availability %", "Performance %", "Quality %", "Output", "NG"]
        for c, h in enumerate(hdr, 1):
            ws.cell(row=machine_start + 1, column=c, value=h)
        _style_header(ws, machine_start + 1, len(hdr))

        for i, (_, row) in enumerate(pm.iterrows()):
            r = machine_start + 2 + i
            ws.cell(row=r, column=1, value=str(row.get("ShiftDate", "")))
            ws.cell(row=r, column=2, value=MACHINE_NAMES.get(row.get("MachineNm", ""), row.get("MachineNm", "")))
            ws.cell(row=r, column=3, value=f'{row.get("oee", 0):.2f}%')
            ws.cell(row=r, column=4, value=f'{row.get("availability", 0):.2f}%')
            ws.cell(row=r, column=5, value=f'{row.get("performance", 0):.2f}%')
            ws.cell(row=r, column=6, value=f'{row.get("quality", 0):.2f}%')
            ws.cell(row=r, column=7, value=row.get("total_output", 0))
            ws.cell(row=r, column=8, value=row.get("total_ng", 0))
            _style_data(ws, r, len(hdr), _alternating_fill(i))

        _auto_width(ws, len(hdr))


def export_time_losses(ws, df: pd.DataFrame):
    ws.title = "Time_Losses"
    _set_dark_bg(ws)
    ws.cell(row=1, column=1, value="// TIME LOSSES (SECONDS)").font = Font(name="Calibri", size=14, bold=True, color=RED)
    ws.cell(row=2, column=1, value="").font = DATA_FONT

    if df.empty:
        ws.cell(row=3, column=1, value="No data.").font = DATA_FONT
        return

    pivot = time_losses_pivot(df)
    if pivot.empty:
        ws.cell(row=3, column=1, value="No data.").font = DATA_FONT
        return

    headers = ["Date", "Entry Wait (s)", "Exit Wait (s)", "Stop (s)", "Transfer (s)", "Run (s)", "Total (s)"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    _style_header(ws, 3, len(headers))

    for i, (_, row) in enumerate(pivot.iterrows()):
        r = 4 + i
        total = sum(row.get(c, 0) for c in ["EntryWaitSec", "ExitWaitSec", "StopSec", "TransferSec", "RunSec"])
        ws.cell(row=r, column=1, value=str(row.get("ShiftDate", "")))
        ws.cell(row=r, column=2, value=int(row.get("EntryWaitSec", 0)))
        ws.cell(row=r, column=3, value=int(row.get("ExitWaitSec", 0)))
        ws.cell(row=r, column=4, value=int(row.get("StopSec", 0)))
        ws.cell(row=r, column=5, value=int(row.get("TransferSec", 0)))
        ws.cell(row=r, column=6, value=int(row.get("RunSec", 0)))
        ws.cell(row=r, column=7, value=int(total))
        _style_data(ws, r, len(headers), _alternating_fill(i))

    _auto_width(ws, len(headers))


def export_operator_activity(ws, op_df: pd.DataFrame):
    ws.title = "Operator_Activity"
    _set_dark_bg(ws)
    ws.cell(row=1, column=1, value="// OPERATOR ACTIVITY").font = Font(name="Calibri", size=14, bold=True, color=CYAN)
    ws.cell(row=2, column=1, value="").font = DATA_FONT

    if op_df.empty:
        ws.cell(row=3, column=1, value="No operator activity data.").font = DATA_FONT
        return

    daily = aggregate_operator_activity(op_df)
    if daily.empty:
        ws.cell(row=3, column=1, value="No data.").font = DATA_FONT
        return

    headers_d = ["Date", "User ID", "Name", "Role", "Total Actions", "Machines (unique)",
                  "Feeder Changes", "Logins", "Logouts", "Scans", "Tech Actions",
                  "Admin Actions"]
    for c, h in enumerate(headers_d, 1):
        ws.cell(row=3, column=c, value=h)
    _style_header(ws, 3, len(headers_d))

    for i, (_, row) in enumerate(daily.iterrows()):
        r = 4 + i
        ws.cell(row=r, column=1, value=str(row.get("ActionDate", "")))
        ws.cell(row=r, column=2, value=row.get("UserId", ""))
        ws.cell(row=r, column=3, value=row.get("UserFullName", ""))
        ws.cell(row=r, column=4, value=row.get("UserRole", ""))
        ws.cell(row=r, column=5, value=int(row.get("TotalActions", 0)))
        ws.cell(row=r, column=6, value=int(row.get("UniqueMachines", 0)))
        ws.cell(row=r, column=7, value=int(row.get("FeederChanges", 0)))
        ws.cell(row=r, column=8, value=int(row.get("Logins", 0)))
        ws.cell(row=r, column=9, value=int(row.get("Logouts", 0)))
        ws.cell(row=r, column=10, value=int(row.get("ScanActions", 0)))
        ws.cell(row=r, column=11, value=int(row.get("TechActions", 0)))
        ws.cell(row=r, column=12, value=int(row.get("AdminActions", 0)))
        _style_data(ws, r, len(headers_d), _alternating_fill(i))

    _auto_width(ws, len(headers_d))

    brk_start = 4 + len(daily) + 2
    ws.cell(row=brk_start, column=1, value="// BREAKDOWN BY USER AND MACHINE").font = Font(name="Calibri", size=11, bold=True, color=CYAN)
    pm = per_user_machine_breakdown(op_df)
    if not pm.empty:
        hdr = ["User ID", "Name", "Role", "Machine", "Operation Type", "Action Count", "Last Action"]
        for c, h in enumerate(hdr, 1):
            ws.cell(row=brk_start + 1, column=c, value=h)
        _style_header(ws, brk_start + 1, len(hdr))

        for i, (_, row) in enumerate(pm.iterrows()):
            r = brk_start + 2 + i
            ws.cell(row=r, column=1, value=row.get("UserId", ""))
            ws.cell(row=r, column=2, value=row.get("UserFullName", ""))
            ws.cell(row=r, column=3, value=row.get("UserRole", ""))
            ws.cell(row=r, column=4, value=MACHINE_NAMES.get(row.get("Machine", ""), row.get("Machine", "")))
            ws.cell(row=r, column=5, value=row.get("OpName", ""))
            ws.cell(row=r, column=6, value=int(row.get("ActionCount", 0)))
            ws.cell(row=r, column=7, value=str(row.get("LastAction", "")))
            _style_data(ws, r, len(hdr), _alternating_fill(i))

        _auto_width(ws, len(hdr))


def export_component_analysis(ws, comp_df: pd.DataFrame):
    ws.title = "Component_Analysis"
    _set_dark_bg(ws)
    ws.cell(row=1, column=1, value="// COMPONENT ANALYSIS & CARRY-OVER").font = Font(name="Calibri", size=14, bold=True, color=RED)
    ws.cell(row=2, column=1, value="").font = DATA_FONT

    if comp_df.empty:
        ws.cell(row=3, column=1, value="No data.").font = DATA_FONT
        return

    carry = detect_carry_over(comp_df)
    if not carry.empty:
        headers = ["Date", "Part No", "Slot", "Machine", "Reel Changes", "Unique Feeders", "Days in Row", "Risk"]
        for c, h in enumerate(headers, 1):
            ws.cell(row=3, column=c, value=h)
        _style_header(ws, 3, len(headers))

        for i, (_, row) in enumerate(carry.iterrows()):
            r = 4 + i
            ws.cell(row=r, column=1, value=str(row.get("InstallDate", "")))
            ws.cell(row=r, column=2, value=row.get("PartNo", ""))
            ws.cell(row=r, column=3, value=row.get("FeederSlot", ""))
            ws.cell(row=r, column=4, value=MACHINE_NAMES.get(str(row.get("Machine", "")), str(row.get("Machine", ""))))
            ws.cell(row=r, column=5, value=int(row.get("ReelCd", 0)))
            ws.cell(row=r, column=6, value=int(row.get("FeederCd", 0)))
            ws.cell(row=r, column=7, value=int(row.get("CarryOverDays", 0)))
            ws.cell(row=r, column=8, value=row.get("Risk", ""))
            fill = CRITICAL_FILL if row.get("Risk") == "CRITICAL" else WARNING_FILL
            _style_data(ws, r, len(headers), fill)

        _auto_width(ws, len(headers))
    else:
        ws.cell(row=3, column=1, value="No carry-over components in this period.").font = DATA_FONT


def export_program_detail(ws, df: pd.DataFrame):
    ws.title = "Program_Detail"
    _set_dark_bg(ws)
    ws.cell(row=1, column=1, value="// PROGRAM DETAILS").font = Font(name="Calibri", size=14, bold=True, color=CYAN)
    ws.cell(row=2, column=1, value="").font = DATA_FONT

    if df.empty:
        ws.cell(row=3, column=1, value="No data.").font = DATA_FONT
        return

    headers = ["Date", "Line", "Machine", "Program", "Runs", "Total Boards",
               "Output", "Run (s)", "Stop (s)", "Avg Cycle (s)", "NG", "Errors"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    _style_header(ws, 3, len(headers))

    for i, (_, row) in enumerate(df.iterrows()):
        r = 4 + i
        ws.cell(row=r, column=1, value=str(row.get("ShiftDate", "")))
        ws.cell(row=r, column=2, value=row.get("LineCd", ""))
        ws.cell(row=r, column=3, value=MACHINE_NAMES.get(str(row.get("MachineNm", "")), str(row.get("MachineNm", ""))))
        ws.cell(row=r, column=4, value=row.get("BaseProgramNm", ""))
        ws.cell(row=r, column=5, value=int(row.get("RunCount", 0)))
        ws.cell(row=r, column=6, value=int(row.get("TotalBoards", 0)))
        ws.cell(row=r, column=7, value=int(row.get("TotalOutput", 0)))
        ws.cell(row=r, column=8, value=int(row.get("TotalRunSec", 0)))
        ws.cell(row=r, column=9, value=int(row.get("TotalStopSec", 0)))
        ws.cell(row=r, column=10, value=round(float(row.get("AvgCycleTimeSec", 0)), 2))
        ws.cell(row=r, column=11, value=int(row.get("TotalNG", 0)))
        ws.cell(row=r, column=12, value=int(row.get("TotalErrors", 0)))
        _style_data(ws, r, len(headers), _alternating_fill(i))

    _auto_width(ws, len(headers))


def export_all(oee_df, time_df, op_df, comp_df, prog_df, filepath: str):
    wb = Workbook()

    ws1 = wb.active
    export_oee_summary(ws1, oee_df)

    ws2 = wb.create_sheet()
    export_daily_oee(ws2, oee_df)

    ws3 = wb.create_sheet()
    export_time_losses(ws3, time_df)

    ws4 = wb.create_sheet()
    export_operator_activity(ws4, op_df)

    ws5 = wb.create_sheet()
    export_component_analysis(ws5, comp_df)

    ws6 = wb.create_sheet()
    export_program_detail(ws6, prog_df)

    wb.save(filepath)
    print(f"  Excel saved: {filepath}")
