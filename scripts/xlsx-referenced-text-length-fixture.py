"""Generate XLSX text-length validation with literal and referenced bounds."""
from pathlib import Path
import sys

from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation


output = Path(sys.argv[1])
if output.exists():
    raise FileExistsError(output)
book = Workbook()
sheet = book.active
sheet.title = "Labels"
for address, value in {
    "H1": 4, "J1": 3, "A2": "😀abc", "A3": "id", "C2": "é", "C3": "e\u0301",
    "D2": "Hi", "D3": "💡", "H2": 2, "I2": 3, "H3": 1, "I3": 1,
    "E2": "go", "E3": "🌞X", "A6": 123, "B6": "id", "C6": "id", "D6": "id",
    "E6": "id", "H5": "=4", "H8": 3, "I8": 2,
}.items():
    sheet[address] = value
for target, operator, first, second, alert in [
    ("A2:A3 C2:C3", "lessThanOrEqual", "$H$1", None, "stop"),
    ("D2:D3", "between", "$H2", "$I2", "warning"),
    ("E2:E3", "between", "2", "J$1", "stop"),
    ("A6", "lessThanOrEqual", "$H$1", None, "stop"),
    ("B6", "between", "-1", "$H$1", "stop"),
    ("C6", "lessThanOrEqual", "$H$1+1", None, "stop"),
    ("D6", "lessThanOrEqual", "$H$5", None, "stop"),
    ("E6", "between", "$H$8", "$I$8", "stop"),
]:
    rule = DataValidation(
        type="textLength", operator=operator, formula1=first, formula2=second,
        allow_blank=False, showErrorMessage=True, errorStyle=alert,
    )
    for area in target.split():
        rule.add(area)
    sheet.add_data_validation(rule)
book.save(output)
