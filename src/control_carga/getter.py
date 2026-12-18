"""This module downloads the Excel from the internet."""

import datetime as dt
from pathlib import Path

import requests

URL = "https://reportes.minenergia.cl/2017"
PUBLIC_SERVICE_ID = "1530"
ENDPOINT = f"{URL}/control_de_carga_EV/{PUBLIC_SERVICE_ID}.xlsx"


def download_report(output: Path) -> bool:
    res = requests.get(ENDPOINT)

    if not res.ok:
        return False

    output.parent.mkdir(exist_ok=True)

    with open(output, "wb") as fp:
        fp.write(res.content)

    return True
