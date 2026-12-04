"""Write and inspect synthetic XLSX external links using openpyxl."""

import argparse
import hashlib
import json
from pathlib import Path

import openpyxl
from openpyxl.packaging.relationship import Relationship
from openpyxl.workbook.external_link.external import ExternalBook, ExternalLink, ExternalSheetNames


def create(path, external):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Inventory"
    sheet.page_margins = None
    sheet.append(["Item", "Units"])
    sheet.append(["Desk", 42])
    sheet["A2"].hyperlink = "https://example.invalid/guide"
    if external:
        link = ExternalLink(externalBook=ExternalBook(
            sheetNames=ExternalSheetNames(sheetName=["Supplier"]), id="rId1",
        ))
        link.file_link = Relationship(
            Id="rId1", type="externalLinkPath", TargetMode="External",
            Target="https://example.invalid/inventory.xlsx",
        )
        book._external_links.append(link)
    book.save(path)


def inspect(path):
    book = openpyxl.load_workbook(path, keep_links=True)
    sheet = book["Inventory"]
    summary = {
        "values": [list(row) for row in sheet.values],
        "formulas": [cell.coordinate for row in sheet for cell in row if cell.data_type == "f"],
        "hyperlink": sheet["A2"].hyperlink.target,
        "externalWorkbooks": [
            {"target": link.file_link.Target, "sheets": list(link.externalBook.sheetNames.sheetName)}
            for link in book._external_links
        ],
    }
    book.close()
    return summary


def main(directory):
    directory.mkdir(parents=True, exist_ok=True)
    files = {}
    for name, external in [("source.xlsx", True), ("control.xlsx", False)]:
        path = directory / name
        create(path, external)
        result = inspect(path)
        assert len(result["externalWorkbooks"]) == int(external)
        assert not result["formulas"]
        files[name] = {"sha256": hashlib.sha256(path.read_bytes()).hexdigest(), **result}
    report = {
        "reader": f"openpyxl {openpyxl.__version__}",
        "fixtureLicense": "CC0-1.0",
        "scope": "Synthetic workbook link and hyperlink inspection, without external data retrieval or calculation.",
        "files": files,
    }
    (directory / "report.json").write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")


def record_export(directory, downloaded):
    report_path = directory / "report.json"
    report = json.loads(report_path.read_text(encoding="utf-8"))
    data = downloaded.read_bytes()
    digest = hashlib.sha256(data).hexdigest()
    actual = inspect(downloaded)
    expected = {key: value for key, value in report["files"]["control.xlsx"].items()
                if key != "sha256"}
    assert actual == expected, actual
    (directory / "converted.xlsx").write_bytes(data)
    report["files"]["converted.xlsx"] = {"sha256": digest, **actual}
    report_path.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    parser.add_argument("--inspect-export", type=Path)
    args = parser.parse_args()
    if args.inspect_export:
        record_export(args.directory, args.inspect_export)
    else:
        main(args.directory)
