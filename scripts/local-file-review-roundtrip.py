"""Verify a browser-downloaded local file review workbook before and after Calc saves it."""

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
        data = workbook['Data']
        cells = {
            f'{sheet.title}!{cell.coordinate}': {
                'value': cell.value.isoformat() if cell.data_type == 'd' else cell.value,
                'type': cell.data_type,
                'format': cell.number_format,
            }
            for sheet in workbook for row in sheet for cell in row if cell.value is not None
        }
        return {
            'sha256': hashlib.sha256(path.read_bytes()).hexdigest(),
            'sheets': workbook.sheetnames,
            'cells': cells,
            'formulaCaches': {
                f'{sheet.title}!{cell.coordinate}': cached[sheet.title][cell.coordinate].value
                for sheet in workbook for row in sheet for cell in row if cell.data_type == 'f'
            },
            'merges': sorted(str(region) for region in data.merged_cells.ranges),
            'note': data['C2'].comment.text,
            'link': data['C2'].hyperlink.target,
            'hiddenRows': sorted(key for key, row in data.row_dimensions.items() if row.hidden),
            'defaultRowHeight': data.sheet_format.defaultRowHeight,
            'dateEpoch': workbook.epoch.isoformat(),
        }
    finally:
        cached.close()
        workbook.close()


def check(observed, saved):
    expected_cells = {
        'Data!A1': ('0001', 's', 'General'),
        'Data!B1': (43, 'n', 'General'),
        'Data!C1': ('=TRUE()', 'f', '"TRUE";"TRUE";"FALSE"') if saved else
                   (True, 'b', '"TRUE";"TRUE";"FALSE"'),
        'Data!D1': ('2024-01-02T00:00:00', 'd', r'yyyy\-mm\-dd'),
        'Data!E1': (0.125, 'n', '#.0%'),
        'Data!F1': ('=SUM(B1:B2)', 'f', 'General'),
        'Data!G1': ('=TYPE(C1)', 'f', 'General'),
        'Data!A2': ('你好\nsecond line', 's', 'General'),
        'Data!B2': (8, 'n', 'General'),
        'Data!C2': ('Source', 's', 'General'),
        'Data!A3': ('Merged title', 's', 'General'),
        'Data!A4': ('Hidden row', 's', 'General'),
        'Other!A1': ('=Data!B1*2', 'f', 'General'),
    }
    expected = {
        'sheets': ['Data', 'Other'],
        'cells': {
            key: dict(value=value, type=kind, format=number_format)
            for key, (value, kind, number_format) in expected_cells.items()
        },
        'formulaCaches': (
            {'Data!C1': 1, 'Data!F1': 51, 'Data!G1': 8, 'Other!A1': 86} if saved else
            {'Data!F1': None, 'Data!G1': None, 'Other!A1': None}
        ),
        'merges': ['A3:B3'],
        'note': 'Public note',
        'link': 'https://example.com/source',
        'hiddenRows': [4],
        'dateEpoch': '1899-12-30T00:00:00',
    }
    for key, value in expected.items():
        if observed[key] != value:
            raise ValueError(f'{key}: expected {value!r}, observed {observed[key]!r}')
    if not saved and observed['cells']['Data!C1']['value'] is not True:
        raise ValueError('Expected a literal boolean in the browser export')
    if saved and type(observed['formulaCaches']['Data!C1']) is not int:
        raise ValueError('Expected a numeric cache for TRUE() in the Calc save')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path, help='reviewed.xlsx downloaded by the browser test')
    parser.add_argument('output', type=Path, help='new evidence directory')
    parser.add_argument('--soffice', default='soffice')
    args = parser.parse_args()

    output = args.output.resolve()
    output.mkdir()
    source = output / 'reviewed.xlsx'
    shutil.copyfile(args.source, source)
    original = inspect(source)
    check(original, saved=False)
    version = subprocess.check_output([args.soffice, '--version'], text=True, timeout=30).strip()
    with TemporaryDirectory(prefix='opensheet-file-review-') as folder:
        temporary = Path(folder)
        subprocess.run([
            args.soffice, f'-env:UserInstallation={(temporary / "profile").as_uri()}',
            '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML',
            '--outdir', folder, str(source),
        ], check=True, timeout=60)
        saved = output / 'calc-saved.xlsx'
        shutil.copyfile(temporary / source.name, saved)
    converted = inspect(saved)
    check(converted, saved=True)
    if hashlib.sha256(source.read_bytes()).hexdigest() != original['sha256']:
        raise ValueError('Calc changed the original download')
    report = {
        'readerVersion': version,
        'inspectorVersion': f'openpyxl {openpyxl.__version__}',
        'artifacts': {source.name: original, saved.name: converted},
    }
    (output / 'report.json').write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8',
    )


if __name__ == '__main__':
    main()
