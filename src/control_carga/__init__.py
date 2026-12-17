import argparse
import datetime as dt

import openpyxl as xl
from rich.console import Console
from rich.table import Table

from control_carga import reader

VERSION = "0.1.0"

console = Console()
print = console.print


def get_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser()

    parser.add_argument("archivo", help="Archivo de control de carga")

    parser.add_argument(
        "--units", help="Solo imprime las unidades en estado verde", action="store_true"
    )

    parser.add_argument("-v", "--version", action="version", version=VERSION)

    return parser


def main() -> int:
    parser = get_parser()
    parsed_args = parser.parse_args()
    file = parsed_args.archivo

    wb = xl.open(file)

    if parsed_args.units:
        units = reader.get_units(wb)

        for unit in units.values():
            print(f"[{unit.id:>5}] {unit.name}")

        print(f"---\nTotal unidades: {len(units)}")

        return 0

    ee_units = reader.get_ee_units(wb)

    now = dt.datetime.now()
    print("Fecha: {}".format(now.strftime("%d-%m-%Y")))

    table = Table(title="Unidades Pendientes Energía Estado Verde", show_lines=True)

    table.add_column("ID", justify="right")
    table.add_column("Nombre")
    table.add_column("Dirección")
    table.add_column("Meses Pendientes")
    table.add_column("Total Meses Reportados", justify="center")

    for unit in ee_units.values():
        if not unit.ee_included or unit.ee_reported_months == 12:
            continue

        id = unit.id
        name = unit.name
        address = unit.address
        reported_count = unit.ee_reported_months

        loaded_months = unit.ee_loaded_months

        if loaded_months is None:
            print("Ha ocurrido un error. (loaded_months = None)")
            return 1

        buffer = ""
        for month, val in loaded_months:
            if not val:
                buffer += month + ", "

        if buffer != "":
            buffer = buffer[:-2]

        table.add_row(str(id), name, address, buffer, str(reported_count))

    print(table)

    return 0
