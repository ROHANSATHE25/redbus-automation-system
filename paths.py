"""Portable Windows paths for RedBus automation."""
from pathlib import Path
from datetime import date

PROJECT_DIR = Path(__file__).resolve().parent
HOME = Path.home()


def desktop_dir() -> Path:
    candidates = [
        HOME / "OneDrive" / "Desktop",
        HOME / "Desktop",
        HOME / "OneDrive" / "سطح المكتب",
    ]
    for p in candidates:
        if p.exists():
            return p
    p = HOME / "Desktop"
    p.mkdir(parents=True, exist_ok=True)
    return p


DESKTOP_DIR = desktop_dir()
MASTER_WORKBOOK = PROJECT_DIR / "Master_Bus_Route_Analysis.xlsx"
TEMPLATE_WORKBOOK = PROJECT_DIR / "NEW ROUTE.xlsx"
BACKUP_DIR = PROJECT_DIR / "backups"
OUTPUT_DIR = DESKTOP_DIR


def get_final_workbook_path(run_date: date) -> Path:
    """Designated single final workbook reflecting run/reference date."""
    date_str = run_date.strftime("%d%b%Y")
    return OUTPUT_DIR / f"Master_Bus_Route_Analysis_{date_str}.xlsx"
