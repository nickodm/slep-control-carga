import datetime as dt
from dataclasses import dataclass

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet


@dataclass
class BaseUnit:
    id: int
    name: str
    commune: str
    address: str
    ee_included: bool | None = None
    ee_reported_months: int | None = None
    ee_loaded_months: list[tuple[str, str]] | None = None


SHEET_UNITS = "E1O1RT2-RT3"
SHEET_ENERGIA = "E1O2RT2"

MONTHS = [
    "Nov",
    "Dic",
    "Ene",
    "Feb",
    "Mar",
    "Abr",
    "May",
    "Jun",
    "Jul",
    "Ago",
    "Sept",
    "Oct",
]


def get_units(wb: Workbook) -> dict[int, BaseUnit]:
    """Get all the units."""
    buffer = {}

    ws: Worksheet = wb[SHEET_UNITS]

    for i in range(18, 99):
        id: int = int(ws[f"H{i}"].value)
        name: str = ws[f"G{i}"].value
        commune: str = ws[f"D{i}"].value
        address: str = ws[f"E{i}"].value

        buffer[id] = BaseUnit(id, name, commune, address)

    return buffer


def get_ee_units(wb: Workbook) -> dict[int, BaseUnit]:
    units = get_units(wb)
    ws = wb[SHEET_ENERGIA]

    for i in range(15, 96):
        included: bool = ws[f"O{i}"].value == "Si"
        unit_id: int = int(ws[f"D{i}"].value)

        unit = units[unit_id]
        unit.ee_included = included

        if not included:
            continue

        reported_months: str = ws[f"AB{i}"].value

        if reported_months != "N/a":
            unit.ee_reported_months = int(reported_months)

        loaded_months = []
        for col in range(16, 16 + 12):
            val = ws.cell(i, col).value == "si"
            month = MONTHS[col - 16]

            loaded_months.append((month, val))

        unit.ee_loaded_months = loaded_months

    return units


def get_report_date(wb: Workbook) -> dt.datetime:
    ws = wb["Resumen"]
    raw = ws["C2"].value
    return raw
