"""Author custom equality filters independently with openpyxl."""
import argparse

from openpyxl import Workbook
from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn

parser = argparse.ArgumentParser()
parser.add_argument('output')
args = parser.parse_args()

rows = [
    ('Status', 'ID'),
    ('North', 42),
    ('north', '42'),
    ('South', 7),
    ('North Q4', 3),
    ('A*?~', 42),
    ('Axx', True),
    (None, None),
    ('#N/A', '#N/A'),
    ('42', 10),
]

book = Workbook()
for index, (name, column, conjunctive, terms) in enumerate([
    ('Numeric Equals', 1, False, [('equal', '42')]),
    ('Numeric Not Equal', 1, False, [('notEqual', '42')]),
    ('Numeric Pair', 1, True, [('notEqual', '42'), ('greaterThanOrEqual', '7')]),
    ('Exact Text', 0, False, [('equal', 'North')]),
    ('Excluded Text', 0, False, [('notEqual', 'North')]),
    ('Exact Or Prefix', 0, False, [('equal', 'South'), ('equal', 'North*')]),
    ('Escaped Literal', 0, False, [('equal', 'A~*~?~~')]),
    ('Unsupported Pattern', 0, False, [('equal', 'N?rth')]),
]):
    sheet = book.active if index == 0 else book.create_sheet()
    sheet.title = name
    for row in rows:
        sheet.append(row)
    sheet.auto_filter.ref = 'A1:B10'
    sheet.auto_filter.filterColumn.append(FilterColumn(
        colId=column,
        customFilters=CustomFilters(_and=conjunctive, customFilter=[
            CustomFilter(operator=operator, val=value) for operator, value in terms
        ]),
    ))
    sheet.row_dimensions[2].hidden = True

book.save(args.output)
