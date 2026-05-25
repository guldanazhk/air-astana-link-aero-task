from __future__ import annotations

from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Optional
import math
import re

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment


EXCHANGE_DATE = "31.03.2023"
INVOICE_DATE = "31.03.2023"
GL_DATE = "31.03.2023"

BASE_DIR = Path(__file__).resolve().parent
SUPPLIER_FILE = BASE_DIR / "24643- Excel2 (002).xlsx"
AIMS_FILE = BASE_DIR / "Crew accommodation Mar-23.xlsx"
TEMPLATE_FILE = BASE_DIR / "загрузочный Link Aero.xlsx"
OUTPUT_FILE = BASE_DIR / "Link_Aero_Result_SSH_Mar23.xlsx"

SUPPLIER_SHEET = "Crew Hotel Details"
AIMS_SHEET = "AIMS"
OUTPUT_SHEET = "Link Aero Trading Agency"

HEADERS = [
    "Supplier", "Contract/Agreement Number", "Contract/Agreement Line Num", "Item from Contract",
    "Exchange_date", "Invoice #", "Invoice Date", "Invoice Line Description", "GL Date", "Flight Date",
    "Quantity", "Currency", "Amount w/o VAT", "VAT Code", "Account", "Cost Centre", "Location",
    "Aircraft", "Flight", "Other Information", "Shipping Date", "Withholding Group",
    "Payment Assignment Code", "Location of rendered", "Date of services", "Description",
]


def clean(v: Any) -> str:
    if pd.isna(v):
        return ""
    return str(v).strip()


def norm_flight(v: Any) -> str:
    return re.sub(r"\s+", "", clean(v).upper())


def norm_time(v: Any) -> str:
    s = clean(v)
    if not s:
        return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return f"{int(v):04d}"
    digits = re.sub(r"\D", "", s)
    return digits.zfill(4)[-4:] if digits else ""


def norm_room(v: Any) -> str:
    s = clean(v).upper()
    if s in {"SGL", "SNGL", "SINGLE"} or "SINGLE" in s or "SGL" in s:
        return "SGL"
    if s in {"DBL", "DOUBLE"} or "DOUBLE" in s or "DBL" in s:
        return "DBL"
    return s


def excel_serial_to_date(serial: float) -> date:
    return date(1899, 12, 30) + timedelta(days=int(serial))


def parse_aims_date(v: Any) -> Optional[date]:
    if pd.isna(v) or clean(v) == "":
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, pd.Timestamp):
        return v.date()
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return excel_serial_to_date(v)
    s = clean(v)
    for fmt in ("%d/%m/%y", "%d/%m/%Y", "%d.%m.%Y", "%d.%m.%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def parse_supplier_date(v: Any) -> Optional[date]:

    if pd.isna(v) or clean(v) == "":
        return None
    if isinstance(v, pd.Timestamp):
        d = v.date()
        return date(2000 + d.day, d.month, d.year % 100)
    if isinstance(v, datetime):
        d = v.date()
        return date(2000 + d.day, d.month, d.year % 100)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        d = excel_serial_to_date(v)
        return date(2000 + d.day, d.month, d.year % 100)
    return parse_aims_date(v)


def parse_manual_date(s: str) -> datetime:
    return datetime.strptime(s, "%d.%m.%Y")


def fmt_date(d: date) -> str:
    return d.strftime("%d.%m.%Y")


def cost_center_from_pos(pos: str) -> Optional[int]:
    p = clean(pos).upper()
    if p in {"CP", "FO"}:
        return 560
    if p in {"FJ", "FY", "PU", "IS"}:  
        return 460
    return None


def read_aims_keys() -> set:
    df = pd.read_excel(AIMS_FILE, sheet_name=AIMS_SHEET, header=None, dtype=object)
    keys = set()
    for _, row in df.iloc[4:].iterrows():
        port = clean(row.iloc[0]).upper()
        if port != "SSH":
            continue
        pos = clean(row.iloc[5]).upper()
        cc = cost_center_from_pos(pos)
        if cc is None:
            continue
        arr_flight = norm_flight(row.iloc[1])
        arr_date = parse_aims_date(row.iloc[3])
        dep_flight = norm_flight(row.iloc[9])
        dep_date = parse_aims_date(row.iloc[10])
        dep_time = norm_time(row.iloc[11])
        room_type = norm_room(row.iloc[20])
        if not arr_date or not dep_date or not dep_flight:
            continue
        keys.add((arr_flight, arr_date, dep_flight, dep_date, dep_time, pos, room_type))
        keys.add((arr_flight, arr_date, dep_flight, dep_date, dep_time, cc, room_type))
        keys.add((dep_flight, dep_date, dep_time, cc, room_type))
    return keys


def read_supplier_amount_lines(aims_keys: set) -> list[dict[str, Any]]:
    df = pd.read_excel(SUPPLIER_FILE, sheet_name=SUPPLIER_SHEET, header=None, dtype=object)
    df = df.iloc[1:]  # remove header row

    ctx = {
        "arr_flight": "",
        "arr_date": None,
        "arr_time": "",
        "dep_flight": "",
        "dep_date": None,
        "dep_time": "",
        "nights": None,
    }
    lines: list[dict[str, Any]] = []

    for _, row in df.iterrows():
        if norm_flight(row.iloc[0]):
            ctx["arr_flight"] = norm_flight(row.iloc[0])
        if parse_supplier_date(row.iloc[1]):
            ctx["arr_date"] = parse_supplier_date(row.iloc[1])
        if norm_time(row.iloc[2]):
            ctx["arr_time"] = norm_time(row.iloc[2])
        if norm_flight(row.iloc[7]):
            ctx["dep_flight"] = norm_flight(row.iloc[7])
        if parse_supplier_date(row.iloc[10]):
            ctx["dep_date"] = parse_supplier_date(row.iloc[10])
        if norm_time(row.iloc[12]):
            ctx["dep_time"] = norm_time(row.iloc[12])
        if isinstance(row.iloc[14], (int, float)) and not pd.isna(row.iloc[14]):
            ctx["nights"] = float(row.iloc[14])

        pos = clean(row.iloc[3]).upper()
        cc = cost_center_from_pos(pos)
        if cc is None or ctx["arr_date"] is None or ctx["dep_date"] is None or ctx["nights"] in (None, 0):
            continue

        for room_type, amount_col, rate in (("SGL", 23, 10.0), ("DBL", 24, 20.0)):
            amount_val = row.iloc[amount_col]
            if pd.isna(amount_val) or clean(amount_val) == "":
                continue
            amount = float(amount_val)
            quantity = amount / rate
            matched = (
                (ctx["arr_flight"], ctx["arr_date"], ctx["dep_flight"], ctx["dep_date"], ctx["dep_time"], pos, room_type) in aims_keys
                or (ctx["arr_flight"], ctx["arr_date"], ctx["dep_flight"], ctx["dep_date"], ctx["dep_time"], cc, room_type) in aims_keys
                or (ctx["dep_flight"], ctx["dep_date"], ctx["dep_time"], cc, room_type) in aims_keys
            )
            if matched:
                lines.append({
                    "arr_date": ctx["arr_date"],
                    "dep_date": ctx["dep_date"],
                    "dep_flight": ctx["dep_flight"],
                    "dep_time": ctx["dep_time"],
                    "room_type": room_type,
                    "cost_center": cc,
                    "quantity": quantity,
                    "amount": amount,
                })
    return lines


def build_upload_rows(lines: list[dict[str, Any]]) -> list[list[Any]]:
    exchange_date = parse_manual_date(EXCHANGE_DATE)
    invoice_date = parse_manual_date(INVOICE_DATE)
    gl_date = parse_manual_date(GL_DATE)

    grouped: dict[tuple, dict[str, Any]] = {}
    for line in lines:
        key = (
            line["arr_date"], line["dep_date"], line["dep_flight"], line["dep_time"],
            line["room_type"], line["cost_center"],
        )
        rec = grouped.setdefault(key, {**line, "quantity": 0.0, "amount": 0.0})
        rec["quantity"] += line["quantity"]
        rec["amount"] += line["amount"]

    rows = []
    for key in sorted(grouped.keys(), key=lambda k: (k[0], k[1], k[2], k[4], k[5])):
        rec = grouped[key]
        room_type = rec["room_type"]
        contract_line = 2 if room_type == "SGL" else 3
        item = "S#3799" if room_type == "SGL" else "S#3800"
        qty = int(round(rec["quantity"])) if math.isclose(rec["quantity"], round(rec["quantity"])) else rec["quantity"]
        amount = int(round(rec["amount"])) if math.isclose(rec["amount"], round(rec["amount"])) else rec["amount"]
        stay = f"{fmt_date(rec['arr_date'])}-{fmt_date(rec['dep_date'])}"

        rows.append([
            "FL0295",
            "F412300050",
            contract_line,
            item,
            exchange_date,
            "",
            invoice_date,
            f"SSH Crew accomm. {stay}",
            gl_date,
            gl_date,
            qty,
            "USD",
            amount,
            "VRTK061",
            7620,
            rec["cost_center"],
            "SSH",
            "000",
            rec["dep_flight"],
            "000",
            "",
            "",
            872,
            "NOKZ",
            exchange_date,
            f"SSH Crew accomm. {rec['dep_flight']} {stay}",
        ])
    return rows


def write_to_template(rows: list[list[Any]]) -> None:
    wb = load_workbook(TEMPLATE_FILE)
    ws = wb[OUTPUT_SHEET]

    # Clear old content in Link Aero sheet.
    for row in ws.iter_rows(min_row=1, max_row=max(ws.max_row, len(rows) + 1), min_col=1, max_col=26):
        for cell in row:
            cell.value = None

    # Header.
    for col_idx, header in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        

    # Data
    for row_idx, row_values in enumerate(rows, start=2):
        for col_idx, value in enumerate(row_values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = Alignment(wrap_text=True)
            if col_idx in {5, 7, 9, 10, 25}:
                cell.number_format = "dd.mm.yyyy"
            elif col_idx == 13:
                cell.number_format = "0.00"
            elif col_idx == 11:
                cell.number_format = "0"

    # Column widths
    widths = {
        "A": 12, "B": 25, "C": 26, "D": 18, "E": 14, "F": 12, "G": 14, "H": 34,
        "I": 14, "J": 14, "K": 12, "L": 10, "M": 15, "N": 12, "O": 10, "P": 12,
        "Q": 10, "R": 10, "S": 12, "T": 18, "U": 14, "V": 20, "W": 25, "X": 20,
        "Y": 16, "Z": 38,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.row_dimensions[1].height = 40
    ws.freeze_panes = "A2"

    wb.save(OUTPUT_FILE)


def main() -> None:
    aims_keys = read_aims_keys()
    supplier_lines = read_supplier_amount_lines(aims_keys)
    upload_rows = build_upload_rows(supplier_lines)
    write_to_template(upload_rows)
    print(f"Created: {OUTPUT_FILE}")
    print(f"Rows: {len(upload_rows)}")
    print(f"Total amount: {sum(row[12] for row in upload_rows):,.2f} USD")


if __name__ == "__main__":
    main()
