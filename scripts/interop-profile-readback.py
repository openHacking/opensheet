"""Independently check scalar and number-format expectations for indexed XLSX profiles."""

from contextlib import closing
from datetime import date, time, timedelta
import json
from pathlib import Path

from openpyxl import __version__, load_workbook
from openpyxl.utils.datetime import MAC_EPOCH, to_excel


MANIFEST = Path(__file__).resolve().parents[1] / "tests/fixtures/interop/manifest.json"


def read_cell(book, address):
    sheet, cell = address.rsplit("!", 1)
    return book[sheet][cell]


def compare(actual, expected, location):
    same_type = type(actual) is type(expected)
    both_numbers = type(actual) in (int, float) and type(expected) in (int, float)
    if actual != expected or not (same_type or both_numbers):
        raise ValueError(f"{location}: expected {expected!r}, read {actual!r}")


def verify(entry):
    source = MANIFEST.parent / entry["source"]
    cells = {**entry["expectedValues"], **entry.get("expectedRecoveredValues", {})}
    formats = entry.get("expectedNumberFormats", {})
    with closing(load_workbook(source, read_only=True, data_only=True)) as book:
        if "expectedDateSystem" in entry:
            epoch = "1904" if book.epoch == MAC_EPOCH else "1900"
            compare(epoch, entry["expectedDateSystem"], f"{entry['id']} date system")
        for address, expected in cells.items():
            value = read_cell(book, address).value
            if isinstance(value, (date, time, timedelta)):
                value = to_excel(value, book.epoch)
            compare(value, expected, f"{entry['id']} {address}")
        for address, expected in formats.items():
            compare(
                read_cell(book, address).number_format,
                expected,
                f"{entry['id']} {address} format",
            )
    return len(cells), len(formats)


def main():
    entries = [
        entry
        for entry in json.loads(MANIFEST.read_text(encoding="utf-8"))["fixtures"]
        if "evidenceFilesPath" in entry
    ]
    if not entries:
        raise ValueError("No indexed XLSX reader profiles")
    readbacks = [verify(entry) for entry in entries]
    print(
        f"openpyxl {__version__} verified {sum(values for values, _ in readbacks)} scalar values "
        f"and {sum(formats for _, formats in readbacks)} number formats across "
        f"{len(entries)} indexed XLSX fixtures."
    )


if __name__ == "__main__":
    main()
