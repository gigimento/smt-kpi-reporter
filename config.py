import os
from pathlib import Path

SQL_SERVER = os.environ.get("DB_SERVER", "localhost\\SQLEXPRESS")
SQL_DATABASE = os.environ.get("DB_NAME", "YourDatabase")

_DRIVERS = [
    "ODBC Driver 17 for SQL Server",
    "ODBC Driver 18 for SQL Server",
    "SQL Server Native Client 11.0",
    "SQL Server",
]

def detect_odbc_driver():
    import pyodbc
    available = {d.strip() for d in pyodbc.drivers()}
    for d in _DRIVERS:
        if d in available:
            return d
    raise RuntimeError(
        f"No suitable ODBC driver found. Installed: {available}"
    )

CONN_STR_TEMPLATE = (
    "DRIVER={{{driver}}};"
    "SERVER={server};"
    "DATABASE={db};"
    "Trusted_Connection=yes;"
)

OEE_TARGETS = {
    "availability": 0.90,
    "performance": 0.95,
    "quality": 0.995,
    "oee": 0.85,
}

OP_CODE_MAP = {
    "1": "Login",
    "2": "Logout",
    "3": "Feeder change",
    "6": "Barcode scan",
    "7": "Program start",
    "8": "Program stop",
    "10": "Shift change",
    "21": "MSL check",
    "31": "Admin modification",
    "32": "Admin deletion",
    "33": "Technical intervention",
    "38": "Automatic (system)",
}

MACHINE_NAMES = {
    "M1": "Machine 1",
    "M2": "Machine 2",
}

ROOT = Path(__file__).parent
