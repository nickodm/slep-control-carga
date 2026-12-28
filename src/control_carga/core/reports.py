import re
from datetime import datetime
from pathlib import Path
from typing import Any, Self

import openpyxl as xl
from openpyxl import Workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.worksheet import Worksheet

MONTHS = (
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
)


class Unit:
    def __init__(self, id: int, name: str, commune: str, address: str) -> None:
        self.id = id
        self.name = name
        self.commune = commune
        self.address = address


class EnergyUnit(Unit):
    def __init__(
        self,
        id: int,
        name: str,
        commune: str,
        address: str,
        loaded_months: tuple[tuple[str, bool]],
    ) -> None:
        super().__init__(id, name, commune, address)
        self.loaded_months = loaded_months
        self.reported_months = 0

        for month, reported in loaded_months:
            if reported:
                self.reported_months += 1

    @classmethod
    def from_unit(cls, unit: Unit, loaded_months: tuple[tuple[str, bool]]) -> Self:
        return cls(unit.id, unit.name, unit.commune, unit.address, loaded_months)


class WaterUnit(Unit):
    def __init__(
        self,
        id: int,
        name: str,
        commune: str,
        address: str,
        reported_months: int,
        used: float,
    ) -> None:
        super().__init__(id, name, commune, address)
        self.reported_months = reported_months
        self.used = used

    @classmethod
    def from_unit(cls, unit: Unit, reported_months: int, used: float) -> Self:
        self = cls.__new__(cls)
        self.id = unit.id
        self.name = unit.name
        self.address = unit.address
        self.commune = unit.commune
        self.reported_months = reported_months
        self.used = used
        return self


def cell_bold_font(cell: Cell, value: Any) -> Cell:
    cell.font = Font(bold=True)
    cell.value = value
    return cell


def write_sheet(
    ws: Worksheet,
    title: str,
    date: datetime,
    cols: tuple[str, ...],
    rows: list[tuple[Any, ...]],
) -> None:
    cell_bold_font(ws["A1"], title)
    ws.merge_cells(start_row=1, end_row=1, start_column=1, end_column=len(cols))

    c_date: Cell = cell_bold_font(ws["A2"], "Fecha").offset(column=1)  # pyright: ignore[reportAssignmentType]
    c_date.number_format = "dd-mm-yyyy"
    c_date.value = date

    for i, header in enumerate(cols, 1):
        cell_bold_font(ws.cell(4, i), header)

    for row, vals in enumerate(rows, 5):
        for col, val in enumerate(vals, 1):
            ws.cell(row, col).value = val

    total_row = 5 + len(rows)
    label = cell_bold_font(ws.cell(total_row, len(cols) - 1), "TOTAL CONTEO")
    label.alignment = Alignment("right")
    ws.cell(total_row, len(cols)).value = len(rows)


class WaterReport:
    SHEET: str = "E1O2RT6"
    PATTERN_WATER: re.Pattern[str] = re.compile(r"^([\d,.]+) m3 - (\d{1,2}) meses$")

    def __init__(self, greport: GeneralReport) -> None:
        self.greport = greport

    def get_units(self) -> dict[int, WaterUnit]:
        base_units = self.greport.get_units()
        ws = self.greport._wb[self.SHEET]

        buffer = {}
        for i in range(13, 94):
            included: bool = ws[f"I{i}"].value == "Si"
            unit_id: int = int(ws[f"D{i}"].value)

            if not included:
                continue

            unit = base_units[unit_id]

            result = self.PATTERN_WATER.search(ws[f"L{i}"].value)

            if result is None:
                continue

            used: str = result.group(1).replace(",", "")
            reported_months: int = int(result.group(2))

            water_unit = WaterUnit.from_unit(
                unit=unit, reported_months=reported_months, used=float(used)
            )

            buffer[unit_id] = water_unit

        return buffer

    def count_pending(self) -> int:
        return sum(u.reported_months < 12 for u in self.get_units().values())

    def to_excel(self, wb: Workbook, sheet_idx: int = 0) -> None:
        rows = [
            (u.id, u.name, u.address, u.used, u.reported_months)
            for u in self.get_units().values()
            if u.reported_months < 12
        ]

        write_sheet(
            wb.create_sheet("Agua", sheet_idx),
            "Unidades Pendientes Agua Estado Verde",
            self.greport.get_date(),
            ("ID", "Nombre", "Dirección", "Consumo (m3)", "Meses Reportados"),
            rows,
        )


class EnergyReport:
    SHEET: str = "E1O2RT2"

    def __init__(self, greport: GeneralReport) -> None:
        self.greport = greport

    def get_units(self) -> dict[int, EnergyUnit]:
        base_units = self.greport.get_units()

        ws = self.greport._wb[self.SHEET]

        buffer: dict[int, EnergyUnit] = {}

        for i in range(15, 96):
            included: bool = ws[f"O{i}"].value == "Si"
            unit_id: int = int(ws[f"D{i}"].value)

            if not included:
                continue

            unit = base_units[unit_id]

            loaded_months = []
            for col in range(16, 16 + 12):
                val = ws.cell(i, col).value == "si"
                month = MONTHS[col - 16]

                loaded_months.append((month, val))

            buffer[unit_id] = EnergyUnit.from_unit(
                unit=unit,
                loaded_months=tuple(loaded_months),
            )

        return buffer

    def count_pending(self) -> int:
        return sum(u.reported_months < 12 for u in self.get_units().values())

    def to_excel(self, wb: Workbook, sheet_idx: int = 0) -> None:
        rows = [
            (
                u.id,
                u.name,
                u.address,
                ", ".join(month for month, reported in u.loaded_months if not reported),
                u.reported_months,
            )
            for u in self.get_units().values()
            if u.reported_months < 12
        ]

        write_sheet(
            wb.create_sheet("Energía", sheet_idx),
            "Unidades Pendientes Energía Estado Verde",
            self.greport.get_date(),
            ("ID", "Nombre", "Dirección", "Meses Pendientes", "Meses Reportados"),
            rows,
        )


class GeneralReport:
    SHEET_UNITS: str = "E1O1RT2-RT3"

    def __init__(self, path: Path) -> None:
        self._wb: Workbook = xl.open(path)

    def get_date(self) -> datetime:
        return self._wb["Resumen"]["C2"].value

    def get_units(self) -> dict[int, Unit]:
        buffer = {}

        ws: Worksheet = self._wb[self.SHEET_UNITS]

        for i in range(18, 99):
            id: int = int(ws[f"H{i}"].value)
            name: str = ws[f"G{i}"].value
            commune: str = ws[f"D{i}"].value
            address: str = ws[f"E{i}"].value

            buffer[id] = Unit(id, name, commune, address)

        return buffer

    def energy(self) -> EnergyReport:
        return EnergyReport(self)

    def water(self) -> WaterReport:
        return WaterReport(self)

    def __enter__(self) -> Self:
        return self

    def __exit__(self, *args, **kwargs) -> None:
        self._wb.close()
