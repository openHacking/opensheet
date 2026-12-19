"""Author a filtered XLSX workbook with explicit zero dimensions."""
import argparse
from io import BytesIO
from zipfile import ZipFile
from xml.etree import ElementTree

from openpyxl import Workbook

parser = argparse.ArgumentParser()
parser.add_argument('output')
args = parser.parse_args()

book = Workbook()
sheet = book.active
sheet.title = 'Dimensions'
for row in [
    ('Name', 'Detail', 'Amount', 'Status'),
    ('Zero height', 'Both axes', 20, 'drop'),
    ('Filtered', 'Hidden column', 30, 'drop'),
    ('Manual hide', 'Hidden column', 40, 'keep'),
    ('Visible', 'Hidden column', 50, 'keep'),
    ('Tail', None, 60, 'keep'),
]:
    sheet.append(row)
sheet.auto_filter.ref = 'A1:D6'
sheet.auto_filter.add_filter_column(3, ['keep'])
sheet.row_dimensions[4].height = 22.5
sheet.row_dimensions[4].hidden = True
for row in (2, 120):
    sheet.row_dimensions[row].height = 1
for column in ('B', 'L'):
    sheet.column_dimensions[column].width = 1

# openpyxl omits explicit zero sizes. Change only the seeded dimension values.
xmlns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ElementTree.register_namespace('', xmlns)
namespace = {'s': xmlns}
buffer = BytesIO()
book.save(buffer)
with ZipFile(buffer) as source, ZipFile(args.output, 'x') as target:
    for entry in source.infolist():
        data = source.read(entry.filename)
        if entry.filename == 'xl/worksheets/sheet1.xml':
            root = ElementTree.fromstring(data)
            for row in root.findall('./s:sheetData/s:row', namespace):
                if row.get('r') in ('2', '120'):
                    row.set('ht', '0')
            for column in root.findall('./s:cols/s:col', namespace):
                if column.get('min') in ('2', '12'):
                    column.set('width', '0')
            data = ElementTree.tostring(root, encoding='utf-8')
        target.writestr(entry, data)
