import io
import sys
from datetime import date
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from thm_calc.config import Params  # noqa: E402

EXAMPLE = ROOT / "examples" / "Viaggi.xlsx"
HEADERS = ["Nome", "Città", "Data Prenotazione", "Data Check-in", "Data Check-out"]


def make_xlsx(rows, headers=HEADERS, title_rows=(), sheet="Viaggi", extra_sheets=None) -> bytes:
    """Crea un .xlsx in memoria. rows: lista di liste allineate a headers."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for t in title_rows:
        ws.append(list(t))
    if headers is not None:
        ws.append(list(headers))
    for r in rows:
        ws.append(list(r))
    for name, content in (extra_sheets or {}).items():
        ws2 = wb.create_sheet(name)
        for r in content:
            ws2.append(list(r))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def person(name="Mario", city="Roma", booking=date(2026, 4, 1), ci=date(2026, 5, 12),
           co=date(2026, 5, 15)):
    return [name, city, booking, ci, co]


@pytest.fixture
def params():
    return Params()


@pytest.fixture
def example_bytes():
    return EXAMPLE.read_bytes()
