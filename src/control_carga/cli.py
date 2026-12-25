import argparse
from pathlib import Path
from typing import Any

import openpyxl as xl
from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.worksheet import Worksheet
from rich.console import Console

from control_carga import VERSION
from control_carga.core import config, getter, reader

console = Console()
print = console.print

error_console = Console(stderr=True, style="red")
eprint = error_console.print


def get_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser()

    parser.add_argument("-v", "--version", action="version", version=VERSION)

    subp = parser.add_subparsers(dest="cmd")

    p_read = subp.add_parser(
        "read", help="Lee y extrae información del reporte de control de carga."
    )

    p_read.add_argument("source", help="Archivo de control de carga")

    p_read.add_argument(
        "--units", help="Solo imprime las unidades en estado verde", action="store_true"
    )

    p_read.add_argument(
        "-o", "--output", help="Archivo de salida del reporte.", default=None, type=Path
    )

    p_download = subp.add_parser(
        "download", help="Descarga el reporte de control de carga del día."
    )
    p_download.add_argument(
        "-o", "--output", help="Archivo de salida del reporte.", default=None, type=Path
    )

    return parser


def cell_bold_font(cell: Cell, value: Any) -> Cell:
    cell.font = Font(bold=True)
    cell.value = value
    return cell


def main() -> int:
    parser = get_parser()
    parsed_args = parser.parse_args()
    conf: dict = config.read_config()

    match parsed_args.cmd:
        case "download":
            should_rename = False

            if parsed_args.output is None:
                dest_path: Path | None = Path(
                    conf.get("control-carga", {}).get("downloads", None)
                )

                if dest_path is None:
                    eprint("Error, no hay carpeta de destino. Ajuste su configuración.")
                    return 1

                dest_path = dest_path / "$reporte_control_carga.tmp.xlsx"
                should_rename = True
            else:
                dest_path = Path(parsed_args.output)

            if dest_path is None:
                eprint("Error, no hay carpeta de destino. Ajuste su configuración.")
                return 1

            res = getter.download_report(dest_path)

            if res:
                print("Reporte descargado.")

                if should_rename:
                    wb = xl.open(dest_path)
                    ee_date = reader.get_report_date(wb)
                    wb.close()
                    name = f"{ee_date.strftime('%Y-%m-%d')} Reporte Control de Carga Sistema Estado Verde"
                    dest_path.rename(dest_path.with_stem(name))

                return 0
            else:
                eprint("Ocurrió un error.")
                return 1

        case "read":
            src_path = Path(parsed_args.source)

            if parsed_args.output is None:
                out_path = None
            else:
                out_path = Path(parsed_args.output)

            wb = xl.open(src_path)

            if parsed_args.units:
                units = reader.get_units(wb)

                for unit in units.values():
                    print(f"[{unit.id:>5}] {unit.name}")

                print(f"---\nTotal unidades: {len(units)}")

                return 0

            ee_units = reader.get_ee_units(wb)
            report_date = reader.get_report_date(wb)

            output_wb = xl.Workbook()
            ws: Worksheet = output_wb.create_sheet("Resumen", 0)
            ws.title = "Resumen"

            cell_bold_font(ws["A1"], "Unidades Pendientes Energía Estado Verde")
            cell_ee_date: Cell = cell_bold_font(ws["A2"], "Fecha").offset(column=1)

            cell_ee_date.number_format = "dd-mm-yyyy"
            cell_ee_date.value = report_date

            cols = ("ID", "Nombre", "Dirección", "Meses Pendientes", "Meses Reportados")

            for i, header in enumerate(cols, 1):
                cell_bold_font(ws.cell(4, i), header)

            ws.merge_cells(start_row=1, end_row=1, start_column=1, end_column=len(cols))

            initial_pos = 5
            counter = 0 + initial_pos
            for unit in ee_units.values():
                if not unit.ee_included or unit.ee_reported_months == 12:
                    continue

                id = unit.id
                name = unit.name
                address = unit.address
                reported_count = unit.ee_reported_months

                loaded_months = unit.ee_loaded_months

                if loaded_months is None:
                    eprint("Ha ocurrido un error. (loaded_months = None)")
                    return 1

                buffer = ""
                for month, val in loaded_months:
                    if not val:
                        buffer += month + ", "

                if buffer != "":
                    buffer = buffer[:-2]

                ws.cell(counter, 1).value = id
                ws.cell(counter, 2).value = name
                ws.cell(counter, 3).value = address
                ws.cell(counter, 4).value = buffer
                ws.cell(counter, 5).value = reported_count

                counter += 1

            counter = counter - initial_pos

            total_cell = ws.cell(counter + initial_pos, len(cols) - 1)
            total_cell.font = Font(bold=True)
            total_cell.alignment = Alignment("right")
            total_cell.value = "TOTAL CONTEO"
            total_cell.offset(column=1).value = counter

            console.rule("RESUMEN CONTROL DE CARGA ENERGÉTICO - SISTEMA ESTADO VERDE")

            print(
                "Fecha del reporte   : {}".format(report_date.strftime("%A, %d-%m-%Y"))
            )
            print(f"Unidades pendientes : {counter}")

            if out_path is None:
                str_date = report_date.strftime("%Y-%m-%d")
                out_path = src_path.with_name(
                    f"{str_date} Resumen Control de Carga.xlsx"
                )

            output_wb.save(out_path)

            return 0

        case other:
            eprint(f"Comando no válido: {other}")
            return 1


def run() -> int:
    try:
        return main()
    except Exception:
        error_console.print_exception()
        return 1
