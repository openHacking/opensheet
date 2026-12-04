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


def inspect(path, quantity, recalculated, named=False):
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
        positions = POSITIONS
        formulas = FORMULAS
        if named:
            expected_name = "'Launch budget'!$D$2"
            names = {name: value.attr_text for name, value in workbook.defined_names.items()}
            if names != {'LaunchQuantity': expected_name}:
                raise ValueError(f'{path.name}: unexpected workbook names {names!r}')
            positions = {**POSITIONS, 'Notes': [*POSITIONS['Notes'], 'F2', 'G2']}
            formulas = {**FORMULAS, 'Notes': [*FORMULAS['Notes'], '=LaunchQuantity', '=(1/(LaunchQuantity-1))']}
            result = '#DIV/0!' if quantity == 1 else 1 / (quantity - 1)
            expected_values['Notes'].extend([quantity, result] if recalculated else [None, None])
        observations = {}
        for name, addresses in positions.items():
            rows = []
            for position, formula, value in zip(addresses, formulas[name], expected_values[name], strict=True):
                source, result = workbook[name][position], cached[name][position]
                observed_formula = source.value if source.data_type == 'f' else None
                expected_type = 'e' if isinstance(value, str) else 'n'
                if (observed_formula != formula or result.value != value
                        or (value is not None and result.data_type != expected_type)):
                    raise ValueError(f'{path.name} {name}!{position}: expected {formula!r} and {value!r}, '
                                     f'observed {observed_formula!r} and {result.value!r}')
                rows.append({'address': position, 'formula': observed_formula,
                             'value': result.value, 'format': source.number_format})
            observations[name] = rows
        notes_format = r'\$#,##0.00' if recalculated else 'General'
        if any(cell['format'] != notes_format for cell in observations['Notes'][:2]):
            raise ValueError(f'{path.name}: unexpected format for the mixed-reference formulas')
        if named and any(cell['format'] != 'General' for cell in observations['Notes'][2:]):
            raise ValueError(f'{path.name}: unexpected format for the named formulas')
        freeze = {sheet.title: sheet.freeze_panes for sheet in workbook}
        if freeze != {'Launch budget': 'A2', 'Notes': None}:
            raise ValueError(f'{path.name}: unexpected frozen panes {freeze!r}')
        return {
            'sha256': hashlib.sha256(path.read_bytes()).hexdigest(),
            'calculated': recalculated,
            'freeze': freeze,
            'cells': observations,
            **({'names': names} if named else {}),
        }
    finally:
        workbook.close()
        cached.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path, help='budget.xlsx from the browser budget export test')
    parser.add_argument('output', type=Path, help='new artifact directory')
    parser.add_argument('--soffice', default='soffice')
    parser.add_argument('--named', action='store_true', help='Verify the LaunchQuantity workbook-name workflow')
    args = parser.parse_args()
    output = args.output.resolve()
    output.mkdir()
    source, edited = output / 'budget.xlsx', output / 'edit-input.xlsx'
    shutil.copyfile(args.source, source)
    initial_quantity, edited_quantity = (3, 1) if args.named else (1, 3)
    report = {
        'readerVersion': subprocess.check_output([args.soffice, '--version'], text=True, timeout=30).strip(),
        'inspectorVersion': f'openpyxl {openpyxl.__version__}',
        'edit': f'openpyxl changes Launch budget!D2 from {initial_quantity} to {edited_quantity} before Calc recalculates',
        'artifacts': {source.name: inspect(source, initial_quantity, False, args.named)},
    }
    workbook = openpyxl.load_workbook(source)
    try:
        workbook['Launch budget']['D2'] = edited_quantity
        workbook.save(edited)
    finally:
        workbook.close()
    report['artifacts'][edited.name] = inspect(edited, edited_quantity, False, args.named)
    with TemporaryDirectory(prefix='opensheet-budget-calc-') as temp:
        profile = (Path(temp) / 'profile').as_uri()
        subprocess.run([
            args.soffice, f'-env:UserInstallation={profile}', '--headless',
            '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', temp, str(source), str(edited),
        ], check=True, capture_output=True, text=True, timeout=60)
        for original, name, quantity in [
            (source, 'calc-initial.xlsx', initial_quantity), (edited, 'calc-edited.xlsx', edited_quantity)
        ]:
            target = output / name
            shutil.copyfile(Path(temp) / original.name, target)
            report['artifacts'][name] = inspect(target, quantity, True, args.named)
    (output / 'report.json').write_text(json.dumps(report, indent=2) + '\n', encoding='utf-8')
    count = 14 if args.named else 12
    print(f"{report['readerVersion']}: verified all {count} formula results in each of two saves")


if __name__ == '__main__':
    main()
