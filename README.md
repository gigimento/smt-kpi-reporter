# SMT KPI Reporter

A CLI tool that extracts production KPIs from a SQL Server database and generates styled Excel (.xlsx) and Word (.docx) reports.

## Features

- **OEE Metrics** — Overall Equipment Effectiveness (Availability, Performance, Quality)
- **Daily Breakdown** — Per-day and per-machine OEE analysis
- **Time Losses** — Entry/exit wait, stop, transfer, and run time analysis
- **Operator Activity** — Per-user action tracking with role-based breakdown
- **Component Analysis** — Carry-over detection (components staying on machines past their expected duration)
- **Program Details** — Per-program production statistics
- **Database Health Check** — Verify table existence and row counts

## Prerequisites

- Python 3.10+
- Microsoft ODBC Driver 17+ for SQL Server
- Access to a SQL Server database with the expected schema

## Installation

```bash
git clone https://github.com/gigimento/smt-kpi-reporter.git
cd smt-kpi-reporter

python -m venv .venv
.venv\Scripts\activate  # Windows
# source .venv/bin/activate  # Linux/macOS

pip install -r requirements.txt
```

## Configuration

Copy `.env.example` to `.env` and adjust:

```env
DB_SERVER=localhost\SQLEXPRESS
DB_NAME=YourDatabase
```

Or set the environment variables directly.

## Usage

```bash
# Generate report for a date range
python cli.py --start 2026-05-18 --end 2026-05-21 --excel report.xlsx --docx report.docx

# Use last N days
python cli.py --last 7 --excel weekly_report.xlsx

# Check database health
python cli.py --health
```

## Expected Database Views/Tables

The tool expects these database objects (adapt queries in `squad_queries.py` to match your schema):

- `V_Custom_OEE_WithCycle` — OEE data with cycle times
- `Custom_DecanPdInfoFact` — Production time loss facts
- `ITS_EqpOpHistory` — Operator action history
- `ITS_ReelChangeHistory` — Component reel change tracking
- `LM_Equipment` — Equipment master data
- `SYS_User` — User master data
- `ITS_Reel` — Reel inventory data

## License

MIT
