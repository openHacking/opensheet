"""Generate and independently read back the XLSX rule-loss fixture (openpyxl 3.1.5)."""

import argparse
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation


def loss_fixture(book):
    first = book.active
    first.title = "Rule data"
    first.append([5, "red"])
    second = book.create_sheet("Other rules")
    second.append([6])
    for sheet, target, kind, formula in (
        (first, "A1:A20", "whole", "0"),
        (first, "B1:B20", "list", '"red,blue"'),
        (second, "A1", "custom", "A1>0"),
    ):
        rule = DataValidation(type=kind, formula1=formula)
        if kind == "whole":
            rule.operator = "greaterThan"
        sheet.add_data_validation(rule)
        rule.add(target)
    first.conditional_formatting.add("A1:A20", CellIsRule(operator="greaterThan", formula=["3"]))
    second.conditional_formatting.add("A1", FormulaRule(formula=["A1>0"]))

    return "xlsx-rule-loss.openpyxl.xlsx"


def decimal_fixture(book):
    data = book.active
    data.title = "Decimal data"
    data.append([5, -2, 42, "=A1+1", 9, 20])
    other = book.create_sheet("Other sheet")
    other.append(["keep"])

    def add(sheet, targets, **options):
        rule = DataValidation(type=options.pop("type", "decimal"), showErrorMessage=True, **options)
        sheet.add_data_validation(rule)
        for target in targets:
            rule.add(target)

    add(data, ["A1", "A101:A102"], formula1="0.25", formula2="25", allowBlank=True)
    add(data, ["B1"], operator="greaterThan", formula1="0", errorStyle="warning")
    add(data, ["C1"], operator="greaterThan", formula1="50")
    add(data, ["D1"], operator="greaterThan", formula1="0", allowBlank=True)
    add(data, ["E1"], operator="greaterThan", formula1="0", showInputMessage=True, prompt="Enter a positive number")
    add(data, ["F1"], operator="greaterThan", formula1="0")
    add(data, ["F1"], type="whole", operator="lessThan", formula1="100")
    add(other, ["G1"], operator="greaterThan", formula1="0")
    add(other, ["H1:H99999"], operator="greaterThan", formula1="0", allowBlank=True)
    return "xlsx-decimal-validation.openpyxl.xlsx"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--decimal", action="store_true", help="Generate the decimal validation import fixture")
    args = parser.parse_args()
    book = Workbook()
    book.properties.created = datetime(2026, 11, 10, tzinfo=timezone.utc)
    filename = (decimal_fixture if args.decimal else loss_fixture)(book)
    raw = BytesIO()
    book.save(raw)
    output = Path(__file__).resolve().parents[1] / "benchmarks" / filename
    with ZipFile(raw) as source, ZipFile(output, "w") as target:
        for name in sorted(source.namelist()):
            data = source.read(name)
            if name == "docProps/core.xml":
                data = re.sub(rb"(<dcterms:modified[^>]*>)[^<]+", rb"\g<1>2026-11-10T00:00:00Z", data)
            target.writestr(ZipInfo(name, (2026, 11, 10, 0, 0, 0)), data, compress_type=ZIP_DEFLATED)

    with output.open("rb") as stream:
        restored = load_workbook(stream)
        if args.decimal:
            data, other = restored.worksheets
            assert [data.cell(1, column).value for column in range(1, 7)] == [5, -2, 42, "=A1+1", 9, 20]
            assert other["A1"].value == "keep"
            rules = data.data_validations.dataValidation
            assert [str(rule.sqref) for rule in rules] == ["A1 A101:A102", "B1", "C1", "D1", "E1", "F1", "F1"]
            assert [str(rule.sqref) for rule in other.data_validations.dataValidation] == ["G1", "H1:H99999"]
            assert (rules[0].formula1, rules[0].formula2, rules[0].allowBlank, rules[0].showErrorMessage) == ("0.25", "25", True, True)
            assert rules[1].errorStyle == "warning" and rules[4].showInputMessage and rules[6].type == "whole"
        else:
            assert [sheet["A1"].value for sheet in restored] == [5, 6]
            assert [[rule.type for rule in sheet.data_validations.dataValidation] for sheet in restored] == [["whole", "list"], ["custom"]]
            assert [len(sheet.conditional_formatting) for sheet in restored] == [1, 1]
        restored.close()
    print(output)


if __name__ == "__main__":
    main()
