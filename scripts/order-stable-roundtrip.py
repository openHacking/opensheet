"""Check the browser-exported order workload with Calc and independent OOXML inspection."""

import argparse
import hashlib
import json
import shutil
import subprocess
from pathlib import Path
from tempfile import TemporaryDirectory

import openpyxl


def inspect(path):
    workbook = openpyxl.load_workbook(path)
    cached = openpyxl.load_workbook(path, data_only=True)
    try:
        orders, summary = workbook['Orders'], workbook['Summary']
        return {
            'sheetNames': workbook.sheetnames,
            'headers': [cell.value for cell in orders[1][:5]],
            'rows': [[cell.value for cell in row] for row in
                     cached['Orders'].iter_rows(min_row=2, max_row=4, max_col=5)],
            'idTypes': [orders[f'A{row}'].data_type for row in range(2, 5)],
            'activeInputs': [orders[f'D{row}'].value for row in range(2, 5)],
            'activeTypes': [orders[f'D{row}'].data_type for row in range(2, 5)],
            'lineFormulas': [orders[f'E{row}'].value for row in range(2, 5)],
            'summaryFormula': summary['A1'].value,
            'summaryCache': cached['Summary']['A1'].value,
            'priceFormats': [orders[f'C{row}'].number_format for row in range(2, 5)],
            'merges': sorted(str(merged) for merged in orders.merged_cells.ranges),
            'title': orders['G1'].value,
        }
    finally:
        workbook.close()
        cached.close()


def check(result, quantity, *, saved, caches):
    active = [True, False, True] if caches or not saved else [None] * 3
    expected = {
        'sheetNames': ['Orders', 'Summary'],
        'headers': ['ID', 'Quantity', 'Price', 'Active', 'Total'],
        'rows': [
            ['0003', 1, 100, active[0], 100 if caches else None],
            ['0002', 2, 7.25, active[1], 14.5 if caches else None],
            ['0001', quantity, 12.5, active[2], quantity * 12.5 if caches else None],
        ],
        'idTypes': ['s', 's', 's'],
        'activeInputs': ['=TRUE()', '=FALSE()', '=TRUE()'] if saved else [True, False, True],
        'activeTypes': ['f'] * 3 if saved else ['b'] * 3,
        'lineFormulas': [f'=(B{row}*C{row})' for row in range(2, 5)],
        'summaryFormula': '=SUM(Orders!E2:E4)',
        'summaryCache': 114.5 + quantity * 12.5 if caches else None,
        'priceFormats': ['0.00'] * 3,
        'merges': ['G1:H1'],
        'title': 'Orders',
    }
    for key, value in expected.items():
        if result[key] != value:
            raise ValueError(f'{key}: expected {value!r}, observed {result[key]!r}')
    # Python equality alone equates booleans with zero and one.
    if any(row[3] is not value for row, value in zip(result['rows'], active)):
        raise ValueError('Order Active column lost its boolean value after calculation')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path, help='browser orders.xlsx or an edited Calc ODS')
    parser.add_argument('output', type=Path, help='new artifact directory')
    parser.add_argument('--soffice', default='soffice')
    parser.add_argument('--calc-ui', action='store_true', help='verify a Calc ODS with Orders!B4 edited to 6')
    args = parser.parse_args()
    extension = '.ods' if args.calc_ui else '.xlsx'
    if args.source.suffix.lower() != extension:
        parser.error(f'Expected a {extension} source for this mode')
    output = args.output.resolve()
    output.mkdir()
    source = output / ('calc-ui-orders.ods' if args.calc_ui else 'orders.xlsx')
    shutil.copyfile(args.source, source)
    version = subprocess.check_output([args.soffice, '--version'], text=True, timeout=30).strip()
    artifacts = {}

    with TemporaryDirectory(prefix='opensheet-order-calc-') as profile:
        def recalculate(path, name):
            with TemporaryDirectory(prefix='opensheet-order-save-') as folder:
                subprocess.run([
                    args.soffice, f'-env:UserInstallation={Path(profile).as_uri()}',
                    '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML',
                    '--outdir', folder, str(path),
                ], check=True, capture_output=True, text=True, timeout=60)
                target = output / name
                shutil.copyfile(Path(folder) / path.with_suffix('.xlsx').name, target)
                return target

        if args.calc_ui:
            artifacts[source.name] = {'sha256': hashlib.sha256(source.read_bytes()).hexdigest()}
            edited = recalculate(source, 'calc-ui-orders.xlsx')
            checks = [(edited, 6, True, True)]
            edit = 'Orders!B4 changed from 4 to 6 and saved as ODS in Calc before headless XLSX conversion'
        else:
            baseline = recalculate(source, 'calc-baseline.xlsx')
            edit_input = output / 'edit-input.xlsx'
            workbook = openpyxl.load_workbook(baseline)
            try:
                workbook['Orders']['B4'] = 6
                workbook.save(edit_input)
            finally:
                workbook.close()
            edited = recalculate(edit_input, 'calc-edited.xlsx')
            checks = [(source, 4, False, False), (baseline, 4, True, True),
                      (edit_input, 6, True, False), (edited, 6, True, True)]
            edit = 'openpyxl changes Orders!B4 from 4 to 6 and writes edit-input.xlsx without caches'

    for path, quantity, saved, caches in checks:
        observed = inspect(path)
        check(observed, quantity, saved=saved, caches=caches)
        artifacts[path.name] = {'sha256': hashlib.sha256(path.read_bytes()).hexdigest(), **observed}
    report = {
        'readerVersion': version,
        'inspectorVersion': f'openpyxl {openpyxl.__version__}',
        'edit': edit,
        'readerMode': 'Headless Calc XLSX save with a temporary profile',
        'artifacts': artifacts,
    }
    (output / 'report.json').write_text(json.dumps(report, indent=2) + '\n', encoding='utf-8')
    observation = 'verified Calc edit 189.5' if args.calc_ui else 'verified baseline 164.5 and edited 189.5'
    print(f'{version}: {observation}')


if __name__ == '__main__':
    main()
