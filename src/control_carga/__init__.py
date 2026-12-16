import argparse
import datetime as dt

import openpyxl as xl

from control_carga import reader

VERSION = "0.1.0"


def get_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser()

    parser.add_argument("archivo", help="Archivo de control de carga")

    parser.add_argument(
        "--units", help="Solo imprime las unidades en estado verde", action="store_true"
    )

    parser.add_argument("-v", "--version", action="version")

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

    for unit in ee_units.values():
        if not unit.ee_included:
            continue

        if unit.ee_reported_months == 12:
            continue

        id = unit.id
        name = unit.name
        address = unit.address

        print(f"=== [{id:>5}] {name} ===")
        print(f"Dirección: {address}")
        print("Faltan: ", end="")

        loaded_months = unit.ee_loaded_months

        if loaded_months is None:
            print("Ha ocurrido un error. (loaded_months = None)")
            return 1

        for month, val in loaded_months:
            if not val:
                print(month, end=", ")
        print()
    return 0
