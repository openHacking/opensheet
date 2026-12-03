"""Independently check indexed XLSX values, formats and text styling with openpyxl."""

from contextlib import closing
from datetime import date, time, timedelta
import json
from pathlib import Path

from openpyxl import __version__, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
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
    strikes = {
        address: style["strike"]
        for address, style in entry.get("expectedBaseStyles", {}).items()
        if "strike" in style
    }
    conditional_strikes = {}
    for group in entry.get("expectedConditionalFormats", []):
        for sample in group["samples"]:
            if "strike" in sample.get("style", {}):
                conditional_strikes.setdefault(group["sheet"], []).append(
                    (sample["range"], sample["style"]["strike"])
                )
    expected_rich = entry.get("expectedRichTextAddresses")
    rich_addresses = []
    read_options = {"rich_text": True} if expected_rich is not None else {}
    read_only = not conditional_strikes and expected_rich is None
    with closing(load_workbook(source, read_only=read_only, data_only=True, **read_options)) as book:
        if "expectedDateSystem" in entry:
            epoch = "1904" if book.epoch == MAC_EPOCH else "1900"
            compare(epoch, entry["expectedDateSystem"], f"{entry['id']} date system")
        for address, expected in cells.items():
            value = read_cell(book, address).value
            if isinstance(value, (date, time, timedelta)):
                value = to_excel(value, book.epoch)
            if isinstance(value, CellRichText):
                if any(isinstance(block, TextBlock) for block in value):
                    rich_addresses.append(address)
                value = str(value)
            compare(value, expected, f"{entry['id']} {address}")
        for address, expected in formats.items():
            compare(
                read_cell(book, address).number_format,
                expected,
                f"{entry['id']} {address} format",
            )
        for address, expected in strikes.items():
            compare(read_cell(book, address).font.strike, expected, f"{entry['id']} {address} strike")
        for sheet, expected in conditional_strikes.items():
            rules = book[sheet].conditional_formatting
            actual = []
            for scope in rules:
                for rule in rules[scope]:
                    font = rule.dxf.font if rule.dxf else None
                    if font is None or font.strike is None:
                        continue
                    for bounds in scope.sqref.ranges:
                        actual.append(({
                            "startRow": bounds.min_row - 1,
                            "endRow": bounds.max_row,
                            "startColumn": bounds.min_col - 1,
                            "endColumn": bounds.max_col,
                        }, font.strike))
            compare(actual, expected, f"{entry['id']} {sheet} differential strike")
        if expected_rich is not None:
            compare(sorted(rich_addresses), sorted(expected_rich), f"{entry['id']} rich text cells")
    rule_styles = sum(map(len, conditional_strikes.values()))
    return len(cells), len(formats), len(strikes) + rule_styles + len(rich_addresses)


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
        f"openpyxl {__version__} verified {sum(values for values, _, _ in readbacks)} scalar values, "
        f"{sum(formats for _, formats, _ in readbacks)} number formats and "
        f"{sum(styles for _, _, styles in readbacks)} text style observations across "
        f"{len(entries)} indexed XLSX fixtures."
    )


if __name__ == "__main__":
    main()
