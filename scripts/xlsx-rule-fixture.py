"""Generate and independently read back the XLSX rule-loss fixture (openpyxl 3.1.5)."""

import argparse
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Font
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


def predicate_fixture(book):
    sheet = book.active
    sheet.title = "Typed rules"
    sheet.append([5, "10", "review", "text", "unverified dependency", "=A1"])
    sheet.append([7, "7", "later", None, "range argument", 11])
    sheet["E3"] = 1
    for target, formula, style in (
        ("A1:A2", "ISNUMBER(A1)", "stop"),
        ("C1:C2", "ISTEXT($D$1)", "warning"),
        ("E1", "ISNUMBER(F1)", "stop"),
        ("E2", "ISNUMBER(F2:F3)", "stop"),
        ("E3", "ISTEXT(E3)", "stop"),
    ):
        rule = DataValidation(type="custom", formula1=formula, showErrorMessage=True, errorStyle=style)
        sheet.add_data_validation(rule)
        rule.add(target)
    for target, formula in (
        ("B1:B2", "AND(ISNUMBER($A1),ISTEXT(B1))"),
        ("E2", "ISNUMBER(F2+1)"),
    ):
        sheet.conditional_formatting.add(target, FormulaRule(formula=[formula], font=Font(b=True)))
    return "xlsx-predicate-rules.openpyxl.xlsx"


def logical_fixture(book):
    sheet = book.active
    sheet.title = "Logic rules"
    sheet.append([7, "text", "parity", "#N/A", "fallback"])
    sheet.append([7, 8, "parity", -1, "fallback"])
    for target, formula in (
        ("C1:C2", "_xlfn.XOR(ISNUMBER($A1),ISNUMBER($B1))"),
        ("E1:E2", "_xlfn.IFNA($D1>0,TRUE())"),
        ("F1", "_xlfn.IFNA(A1,TRUE())"),
    ):
        sheet.conditional_formatting.add(target, FormulaRule(formula=[formula], font=Font(b=True)))
    return "xlsx-logical-rules.openpyxl.xlsx"


BLANK_COUNT_RULES = (
    ("D2:D4", "COUNTBLANK($A2:$C2)>0"),
    ("G2:G3", "COUNTBLANK($A$8:$B$8)=1"),
    ("H1", "COUNTBLANK(A1:A257)>0"),
    ("H2", "COUNTBLANK(0)>0"),
)


def countblank_fixture(book):
    sheet = book.active
    sheet.title = "Completion rules"
    sheet.append(["Item", "Status", "Quantity", "Review"])
    sheet.append(["First", '=""', 0, "review"])
    sheet.append(["Second", False, 7, "review"])
    sheet.append(["Third", " ", "#DIV/0!", "review"])
    sheet["B8"] = 0
    for target, expression in BLANK_COUNT_RULES:
        sheet.conditional_formatting.add(target, FormulaRule(formula=[expression], font=Font(b=True)))
    return "xlsx-countblank-rules.openpyxl.xlsx"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    profiles = parser.add_mutually_exclusive_group()
    profiles.add_argument("--decimal", action="store_true", help="Generate the decimal validation import fixture")
    profiles.add_argument("--predicates", action="store_true", help="Generate the scalar predicate rules fixture")
    profiles.add_argument("--logical", action="store_true", help="Generate the XOR and IFNA rules fixture")
    profiles.add_argument(
        "--countblank", action="store_true", help="Generate the COUNTBLANK rules fixture"
    )
    args = parser.parse_args()
    book = Workbook()
    book.properties.created = datetime(2026, 11, 10, tzinfo=timezone.utc)
    fixture = (
        countblank_fixture if args.countblank
        else logical_fixture if args.logical
        else predicate_fixture if args.predicates
        else decimal_fixture if args.decimal
        else loss_fixture
    )
    filename = fixture(book)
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
        if args.countblank:
            sheet = restored["Completion rules"]
            assert [sheet[cell].data_type for cell in ("B2", "B3", "B4", "C4")] == ["f", "b", "s", "e"]
            for target, expression in BLANK_COUNT_RULES:
                rule = sheet.conditional_formatting[target][0]
                assert rule.formula == [expression] and rule.dxf.font.b
        elif args.logical:
            sheet = restored["Logic rules"]
            assert [sheet[cell].data_type for cell in ("A1", "B1", "D1", "D2")] == ["n", "s", "e", "n"]
            assert [sheet.conditional_formatting[target][0].formula[0] for target in ("C1:C2", "E1:E2", "F1")] == [
                "_xlfn.XOR(ISNUMBER($A1),ISNUMBER($B1))",
                "_xlfn.IFNA($D1>0,TRUE())",
                "_xlfn.IFNA(A1,TRUE())",
            ]
            assert all(sheet.conditional_formatting[target][0].dxf.font.b for target in ("C1:C2", "E1:E2", "F1"))
        elif args.predicates:
            sheet = restored["Typed rules"]
            assert [sheet[cell].data_type for cell in ("A1", "B1", "F1")] == ["n", "s", "f"]
            assert [(str(rule.sqref), rule.formula1, rule.errorStyle) for rule in sheet.data_validations.dataValidation] == [
                ("A1:A2", "ISNUMBER(A1)", "stop"), ("C1:C2", "ISTEXT($D$1)", "warning"),
                ("E1", "ISNUMBER(F1)", "stop"), ("E2", "ISNUMBER(F2:F3)", "stop"), ("E3", "ISTEXT(E3)", "stop"),
            ]
            assert [sheet.conditional_formatting[target][0].formula[0] for target in ("B1:B2", "E2")] == [
                "AND(ISNUMBER($A1),ISTEXT(B1))", "ISNUMBER(F2+1)",
            ]
            assert sheet.conditional_formatting["B1:B2"][0].dxf.font.b is True
        elif args.decimal:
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
