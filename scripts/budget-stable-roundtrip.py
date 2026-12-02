"""Recalculate a browser-exported budget in Calc and inspect it with openpyxl."""

import argparse
import hashlib
import json
import shutil
import subprocess
from pathlib import Path
from tempfile import TemporaryDirectory

import openpyxl


POSITIONS = {
    'Launch budget': ['D2', *[f'F{row}' for row in range(2, 12)]],
    'Notes': ['D2', 'E2'],
}
FORMULAS = {
    'Launch budget': [None, *[f'=D{row}*E{row}' for row in range(2, 11)], '=SUM(F2:F10)'],
    'Notes': ["='Launch budget'!$D2*'Launch budget'!E$2", "='Launch budget'!$D$2+'Launch budget'!E$2"],
}


def inspect(path, quantity, recalculated):
    workbook = openpyxl.load_workbook(path)
    cached = openpyxl.load_workbook(path, data_only=True)
    try:
        if workbook.sheetnames != list(POSITIONS):
            raise ValueError(f'Unexpected worksheets in {path.name}: {workbook.sheetnames}')
        lines = [2400 * quantity, 3800, 900, 1800, 1400, 147, 650, 1200, 800]
        expected_values = {
            'Launch budget': [quantity, *lines, sum(lines)] if recalculated else [quantity, *[None] * 10],
            'Notes': [quantity * 2400, quantity + 2400] if recalculated else [None, None],
        }
        observations = {}
        for name, positions in POSITIONS.items():
            rows = []
            for position, formula, value in zip(positions, FORMULAS[name], expected_values[name], strict=True):
                source, result = workbook[name][position], cached[name][position]
                observed_formula = source.value if source.data_type == 'f' else None
                if (observed_formula != formula or result.value != value
                        or (value is not None and result.data_type != 'n')):
                    raise ValueError(f'{path.name} {name}!{position}: expected {formula!r} and {value!r}, '
                                     f'observed {observed_formula!r} and {result.value!r}')
                rows.append({'address': position, 'formula': observed_formula,
                             'value': result.value, 'format': source.number_format})
            observations[name] = rows
        notes_format = r'\$#,##0.00' if recalculated else 'General'
        if any(cell['format'] != notes_format for cell in observations['Notes']):
            raise ValueError(f'{path.name}: unexpected format for the mixed-reference formulas')
        freeze = {sheet.title: sheet.freeze_panes for sheet in workbook}
        if freeze != {'Launch budget': 'A2', 'Notes': None}:
            raise ValueError(f'{path.name}: unexpected frozen panes {freeze!r}')
        return {
            'sha256': hashlib.sha256(path.read_bytes()).hexdigest(),
            'calculated': recalculated,
            'freeze': freeze,
            'cells': observations,
        }
    finally:
        workbook.close()
        cached.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path, help='budget.xlsx from the browser budget export test')
    parser.add_argument('output', type=Path, help='new artifact directory')
    parser.add_argument('--soffice', default='soffice')
    args = parser.parse_args()
    output = args.output.resolve()
    output.mkdir()
    source, edited = output / 'budget.xlsx', output / 'edit-input.xlsx'
    shutil.copyfile(args.source, source)
    report = {
        'readerVersion': subprocess.check_output([args.soffice, '--version'], text=True, timeout=30).strip(),
        'inspectorVersion': f'openpyxl {openpyxl.__version__}',
        'edit': 'openpyxl changes Launch budget!D2 from 1 to 3 before Calc recalculates',
        'artifacts': {source.name: inspect(source, 1, False)},
    }
    workbook = openpyxl.load_workbook(source)
    try:
        workbook['Launch budget']['D2'] = 3
        workbook.save(edited)
    finally:
        workbook.close()
    report['artifacts'][edited.name] = inspect(edited, 3, False)
    with TemporaryDirectory(prefix='opensheet-budget-calc-') as temp:
        profile = (Path(temp) / 'profile').as_uri()
        subprocess.run([
            args.soffice, f'-env:UserInstallation={profile}', '--headless',
            '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', temp, str(source), str(edited),
        ], check=True, capture_output=True, text=True, timeout=60)
        for original, name, quantity in [(source, 'calc-initial.xlsx', 1), (edited, 'calc-edited.xlsx', 3)]:
            target = output / name
            shutil.copyfile(Path(temp) / original.name, target)
            report['artifacts'][name] = inspect(target, quantity, True)
    (output / 'report.json').write_text(json.dumps(report, indent=2) + '\n', encoding='utf-8')
    print(f"{report['readerVersion']}: verified all 12 formula results in each of two saves")


if __name__ == '__main__':
    main()
