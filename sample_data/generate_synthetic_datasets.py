"""
Synthetic Demonstration Dataset Generator for RedBus Automation System.

Generates 100% synthetic, privacy-safe sample Excel workbooks and JSON seat layout
payloads for demonstration, documentation, and offline validation.
Contains ZERO real operator data, confidential fares, or production records.
"""

import json
from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT_DIR = Path(__file__).resolve().parent


def _style_header(ws, row_idx: int, col_count: int, fill_hex: str = "1F4E78"):
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border


def generate_task1_sample():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pune-Bengaluru (Sample)"

    headers = [
        "Sr No",
        "Route",
        "Direction",
        "Travel Date",
        "Operator (Synthetic)",
        "Bus Model",
        "Booked Seats",
        "Total Seats",
        "Book %",
        "Actual Rate (INR)",
        "Basic Rate (INR)",
        "Basic % High",
        "Average Rate (INR)",
        "Discount %",
        "Departure Point",
        "Departure Time",
        "Arrival Point",
        "Arrival Time",
        "Total Running Hrs",
        "Validation Status",
    ]
    ws.append(headers)
    _style_header(ws, 1, len(headers))

    rows = [
        (1, "Pune - Bengaluru", "ONWARD", "2026-12-03", "DemoLine Express", "Volvo Multi-Axle B11R Sleeper", 24, 36, 1350, 1650, 1450, "Wakad Hub", "21:00", "Majestic Terminal", "09:30", "VERIFIED"),
        (2, "Pune - Bengaluru", "ONWARD", "2026-12-03", "Horizon Coaches", "Scania Metrolink AC Sleeper", 18, 30, 1420, 1700, 1500, "Swargate Plaza", "21:30", "Anand Rao Circle", "10:15", "VERIFIED"),
        (3, "Pune - Bengaluru", "ONWARD", "2026-12-03", "Summit Mobility", "BharatBenz 2+1 AC Sleeper", 27, 36, 1280, 1550, 1350, "Katraj Bypass", "22:00", "Silk Board", "11:00", "VERIFIED"),
        (4, "Pune - Bengaluru", "ONWARD", "2026-12-03", "Meridian Transit", "Ashok Leyland AC Seater/Sleeper", 15, 40, 1050, 1250, 1100, "Hinjewadi Phase 1", "20:15", "Yeshwanthpur", "08:45", "VERIFIED"),
    ]

    for idx, r in enumerate(rows, start=2):
        ws.cell(idx, 1, r[0])
        ws.cell(idx, 2, r[1])
        ws.cell(idx, 3, r[2])
        ws.cell(idx, 4, r[3])
        ws.cell(idx, 5, r[4])
        ws.cell(idx, 6, r[5])
        ws.cell(idx, 7, r[6])
        ws.cell(idx, 8, r[7])
        # Exact Task 1 business-logic contract formulas
        c_i = ws.cell(idx, 9, f"=G{idx}/H{idx}*100")
        c_i.number_format = '0.00"%"'
        ws.cell(idx, 10, r[8])
        ws.cell(idx, 11, r[9])
        c_l = ws.cell(idx, 12, f"=(K{idx}-J{idx})/K{idx}*100")
        c_l.number_format = '0.00"%"'
        ws.cell(idx, 13, r[10])
        c_n = ws.cell(idx, 14, f"=(K{idx}-M{idx})/K{idx}*100")
        c_n.number_format = '0.00"%"'
        ws.cell(idx, 15, r[11])
        ws.cell(idx, 16, r[12])
        ws.cell(idx, 17, r[13])
        ws.cell(idx, 18, r[14])
        ws.cell(idx, 19, "12:30")
        ws.cell(idx, 20, r[15])

    for col in ws.columns:
        col_letter = col[0].column_letter
        ws.column_dimensions[col_letter].width = max(len(str(col[0].value or "")) + 4, 14)

    wb.save(OUT_DIR / "synthetic_task1_bus_listing.xlsx")


def generate_task2_sample():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pune-Hyderabad (Sample)"

    headers = [
        "Operator (Synthetic)",
        "Bus Model",
        "Departure",
        "01-Dec Rate", "01-Dec Booked",
        "02-Dec Rate", "02-Dec Booked",
        "03-Dec Rate", "03-Dec Booked",
        "04-Dec Rate", "04-Dec Booked",
    ]
    ws.append(headers)
    _style_header(ws, 1, len(headers), fill_hex="2E75B6")

    rows = [
        ("DemoLine Express", "Volvo Multi-Axle Sleeper", "22:00", 1150, 22, 1200, 26, 1250, 19, 1100, 12),
        ("Horizon Coaches", "Scania AC Sleeper", "22:30", 1180, 18, 1220, 21, 1300, 25, 1150, 10),
        ("Summit Mobility", "BharatBenz AC Sleeper", "23:00", 1050, 28, 1090, 30, 1120, 20, 990, 14),
    ]
    for r in rows:
        ws.append(list(r))

    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 16

    wb.save(OUT_DIR / "synthetic_task2_datewise_rates.xlsx")


def generate_task3_sample():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pune-Bengaluru"

    ws.append(["SYNTHETIC TASK 3 — HISTORICAL COMPARISON MATRIX (JOURNEY DATE x COLLECTION DATE)"])
    ws.append(["Operator (Synthetic)", "Metric", "Collection Date", "01-Dec-2026", "02-Dec-2026", "03-Dec-2026", "04-Dec-2026", "05-Dec-2026"])
    _style_header(ws, 2, 8, fill_hex="385723")

    rows = [
        ("DemoLine Express", "Actual Rate (INR)", "2026-12-01", 1320, 1340, 1360, 1290, 1410),
        ("DemoLine Express", "Actual Rate (INR)", "2026-12-02", "-", 1350, 1380, 1310, 1450),
        ("DemoLine Express", "Actual Rate (INR)", "2026-12-03", "-", "-", 1350, 1330, 1490),
        ("DemoLine Express", "Booked Seats", "2026-12-01", 28, 22, 16, 11, 9),
        ("DemoLine Express", "Booked Seats", "2026-12-02", "-", 31, 21, 15, 12),
        ("DemoLine Express", "Booked Seats", "2026-12-03", "-", "-", 24, 19, 17),
    ]
    for r in rows:
        ws.append(list(r))

    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 18

    wb.save(OUT_DIR / "synthetic_task3_historical_comparison.xlsx")


def generate_synthetic_seat_layout():
    payload = {
        "synthetic_dataset": True,
        "generated_date": str(date(2026, 12, 3)),
        "route": "Pune - Bengaluru",
        "operator": "DemoLine Express",
        "service_id": "DEMO_SVC_001",
        "seatList": [
            {"Id": "L1", "Z": 0, "isAvailable": False, "IsBlocked": False, "fares": {"DP": 1350, "OP": 1650, "BusOperatorGST": 0}},
            {"Id": "L2", "Z": 0, "isAvailable": True, "IsBlocked": False, "fares": {"DP": 1450, "OP": 1650, "BusOperatorGST": 0}},
            {"Id": "L3", "Z": 0, "isAvailable": True, "IsBlocked": False, "fares": {"DP": 1450, "OP": 1650, "BusOperatorGST": 0}},
            {"Id": "U1", "Z": 1, "isAvailable": False, "IsBlocked": False, "fares": {"DP": 1350, "OP": 1550, "BusOperatorGST": 0}},
            {"Id": "U2", "Z": 1, "isAvailable": True, "IsBlocked": True, "fares": {"DP": 1450, "OP": 1550, "BusOperatorGST": 0}},
            {"Id": "RB_AISLE", "Z": 0, "isSeat": False, "Width": 0, "Height": 0},
        ],
    }
    (OUT_DIR / "synthetic_seat_layout.json").write_text(json.dumps(payload, indent=2), encoding="utf-8")


if __name__ == "__main__":
    generate_task1_sample()
    generate_task2_sample()
    generate_task3_sample()
    generate_synthetic_seat_layout()
    print("Synthetic demonstration datasets generated successfully in:", OUT_DIR)
