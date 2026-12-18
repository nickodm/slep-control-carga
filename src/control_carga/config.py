from pathlib import Path

import tomlkit as tkit
from platformdirs import PlatformDirs

_pdirs = PlatformDirs("control-carga", "Nicolás Miranda", "1", ensure_exists=True)

config_path: Path = _pdirs.user_config_path
config_file_path: Path = config_path / "config.toml"


def create_config() -> None:
    config_path.mkdir(exist_ok=True)

    doc = tkit.TOMLDocument()

    table = tkit.table()

    table.add(
        tkit.comment(
            "Carpeta en la que se guardarán los reportes de control de carga descargados."
        )
    )
    table.add(
        "downloads", str(_pdirs.user_downloads_path / "Reportes Control de Carga")
    )

    doc.add("control-carga", table)

    with open(config_file_path, "w", encoding="utf-8") as fp:
        tkit.dump(doc, fp)


def read_config() -> dict:
    if not config_file_path.exists():
        create_config()

    with open(config_file_path, "r") as fp:
        return dict(tkit.load(fp))
