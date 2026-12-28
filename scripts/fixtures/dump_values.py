"""Dumps every cell value of the fixtures with openpyxl, as an independent oracle.

    python3 scripts/fixtures/dump_values.py

Writes fixtures/values/<file>.json. The core's decoder tests compare against
these files, so a decoding bug cannot hide behind a self-consistent round trip.
"""

import datetime
import json
from pathlib import Path

import openpyxl
from openpyxl.worksheet.formula import ArrayFormula

ROOT = Path(__file__).resolve().parents[2] / "fixtures"


def scalar(cell):
    value = cell.value
    if value is None:
        return None
    if cell.data_type == "e":
        return {"type": "error", "value": value}
    if isinstance(value, bool):
        return {"type": "boolean", "value": value}
    if isinstance(value, (int, float)):
        return {"type": "number", "value": value}
    if isinstance(value, datetime.datetime):
        return {"type": "date", "value": value.isoformat(timespec="milliseconds")}
    if isinstance(value, datetime.date):
        return {"type": "date", "value": value.isoformat() + "T00:00:00.000"}
    if isinstance(value, datetime.time):
        return {"type": "time", "value": value.isoformat(timespec="milliseconds")}
    if isinstance(value, datetime.timedelta):
        return {"type": "duration", "value": value.total_seconds()}
    return {"type": "string", "value": str(value)}


def dump(path: Path) -> dict:
    formulas = openpyxl.load_workbook(path)
    cached = openpyxl.load_workbook(path, data_only=True)
    sheets = {}
    for ws in formulas.worksheets:
        values = cached[ws.title]
        cells = {}
        for row in ws.iter_rows():
            for cell in row:
                result = scalar(values[cell.coordinate])
                if isinstance(cell.value, ArrayFormula):
                    entry = {"type": "formula", "formula": cell.value.text, "array": cell.value.ref}
                elif cell.data_type == "f":
                    entry = {"type": "formula", "formula": cell.value}
                else:
                    entry = scalar(cell)
                if entry is None:
                    continue
                if entry["type"] == "formula" and result is not None:
                    entry["result"] = result
                cells[cell.coordinate] = entry
        sheets[ws.title] = cells
    return {"producer": f"openpyxl {openpyxl.__version__}", "sheets": sheets}


if __name__ == "__main__":
    manifest = json.loads((ROOT / "manifest.json").read_text())
    (ROOT / "values").mkdir(exist_ok=True)
    for entry in manifest["files"]:
        if not entry.get("valueOracle", False):
            continue
        name = Path(entry["file"]).name
        out = ROOT / "values" / f"{name}.json"
        out.write_text(json.dumps(dump(ROOT / entry["file"]), ensure_ascii=False, indent=1) + "\n")
        print("wrote", out)
