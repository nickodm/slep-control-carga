import argparse
from pathlib import Path

import openpyxl as xl
from rich.console import Console

from control_carga import VERSION
from control_carga.core import config, getter
from control_carga.core.reports import GeneralReport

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
                    with GeneralReport(dest_path) as report:
                        ee_date = report.get_date()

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

            with GeneralReport(src_path) as report:
                if parsed_args.units:
                    units = report.get_units()

                    for unit in units.values():
                        print(f"[{unit.id:>5}] {unit.name}")

                    print(f"---\nTotal unidades: {len(units)}")

                    return 0

                report_date = report.get_date()
                energy = report.energy()
                water = report.water()

                output_wb = xl.Workbook()
                energy.to_excel(output_wb, 0)
                water.to_excel(output_wb, 1)
                del output_wb["Sheet"]

                console.rule("RESUMEN CONTROL DE CARGA - SISTEMA ESTADO VERDE")

                print(
                    "Fecha del reporte            : {}".format(
                        report_date.strftime("%A, %d-%m-%Y")
                    )
                )
                print(f"Unidades pendientes (energía): {energy.count_pending()}")
                print(f"Unidades pendientes (agua)   : {water.count_pending()}")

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
