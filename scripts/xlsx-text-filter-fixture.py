"""Author XLSX text filters independently of the OpenSheet adapter."""
import argparse

from openpyxl import Workbook
from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn

parser = argparse.ArgumentParser()
parser.add_argument('output')
args = parser.parse_args()

rows = [
    ('Status', 'Amount'),
    ('North A*?~ Q4', 10),
    ('Draft north demo', 15),
    ('South Q4', 20),
    ('north beta', 30),
    ('A?~ Echo', 8),
    ('xA*?~y', 10),
    ('NORTH Q4', 2),
    (None, 7),
    (42, 6),
]

book = Workbook()
for index, (name, terms) in enumerate([
    ('Contains', [('equal', '*A~*~?~~*')]),
    ('Starts', [('equal', 'North*')]),
    ('Ends', [('equal', '*Q4')]),
    ('Not Contains', [('notEqual', '*draft*')]),
    ('Alternatives', [('equal', 'North*'), ('equal', '*Q4')]),
    ('And Amount', [('equal', 'North*')]),
]):
    sheet = book.active if index == 0 else book.create_sheet()
    sheet.title = name
    for row in rows:
        sheet.append(row)
    sheet.auto_filter.ref = 'A1:B10'
    sheet.auto_filter.filterColumn.append(FilterColumn(
        colId=0,
        customFilters=CustomFilters(customFilter=[
            CustomFilter(operator=operator, val=value) for operator, value in terms
        ]),
    ))
    if name == 'And Amount':
        sheet.auto_filter.filterColumn.append(FilterColumn(
            colId=1,
            customFilters=CustomFilters(customFilter=[
                CustomFilter(operator='greaterThanOrEqual', val='10'),
            ]),
        ))
    sheet.row_dimensions[2].hidden = True

book.save(args.output)
