"""Generate independent XLSX frozen-pane variants for import verification."""
import argparse
import json
import openpyxl

parser = argparse.ArgumentParser()
parser.add_argument('output')
parser.add_argument('--scrolled', action='store_true')
args = parser.parse_args()
book = openpyxl.Workbook()
for index, (name, pane, origin) in enumerate([
    ('Rows', 'A5', 'E80'), ('Columns', 'D1', 'M41'), ('Both', 'C4', 'G20'),
]):
    sheet = book.active if index == 0 else book.create_sheet()
    sheet.title = name
    sheet['A1'] = index + 1
    sheet.freeze_panes = pane
    if args.scrolled:
        sheet.sheet_view.pane.topLeftCell = origin
        sheet[origin] = f'{name} scroll origin'
book.save(args.output)
readback = openpyxl.load_workbook(args.output)
if not args.scrolled:
    print(json.dumps({'openpyxl': openpyxl.__version__, 'panes': [readback[name].freeze_panes for name in readback.sheetnames]}))
else:
    print(json.dumps({'openpyxl': openpyxl.__version__, 'panes': [
        {
            'sheet': sheet.title,
            'rows': sheet.sheet_view.pane.ySplit or 0,
            'columns': sheet.sheet_view.pane.xSplit or 0,
            'topLeftCell': sheet.sheet_view.pane.topLeftCell,
        }
        for sheet in readback
    ]}))
