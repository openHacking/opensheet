import { describe, expect, it } from 'vitest';
import {
  createWorkbook,
  formatValue,
  isSupportedNumberFormat,
  openWorkbook,
} from '@opensheetjs/core';
import { copyText } from '../packages/renderer/src/clipboard.js';

describe('number format support profile', () => {
  it('formats mixed fractions with alignment, a fixed denominator, and whole number carry', () => {
    const space = '\u2007';
    for (const [value, code, display] of [
      [0.25, '# ?/?', ' 1/4'],
      [-0.25, '# ?/?', '- 1/4'],
      [1.33, '# ??/??', '1 32/97'],
      [0.99, '# ??/??', ' 98/99'],
      [Math.PI, '# ???/???', `3 ${space}16/113`],
      [1.33, '# ???/???', `1 ${space}33/100`],
      [1 / 999, '# ???/???', ` ${space.repeat(2)}1/999`],
      [-1.25, '# ?/16', '-1 4/16'],
      [0.03125, '# ?/16', ' 1/16'],
      [0.98, '# ?/16', `1 ${space} ${space.repeat(2)}`],
      [-0.99, '# ?/?', `-1 ${space} ${space}`],
      [-Number.MIN_VALUE, '# ???/???', `0 ${space.repeat(3)} ${space.repeat(3)}`],
      [0, '# ?/2', `0 ${space} ${space}`],
      [1e21, '# ?/?', `1000000000000000000000 ${space} ${space}`],
      ['1/4', '# ?/?', '1/4'],
      [true, '# ?/?', 'TRUE'],
      [null, '# ?/?', ''],
    ] as const) {
      expect(isSupportedNumberFormat(code), code).toBe(true);
      expect(formatValue(value, code), `${value} ${code}`).toBe(display);
    }
    for (const code of ['?/?', '# ?/??', '# ????/????', '# ?/1', '# ?/1000', '# ?/16;@'])
      expect(isSupportedNumberFormat(code), code).toBe(false);
  });

  it('finds a nearest fraction within each denominator limit', () => {
    for (const width of [1, 2, 3]) {
      const placeholder = '?'.repeat(width);
      const code = `# ${placeholder}/${placeholder}`;
      const limit = 10 ** width - 1;
      for (let sample = 0; sample < 250; sample++) {
        const value = ((sample * 36_761) % 100_003) / 100_003;
        const display = formatValue(value, code);
        const [numerator, denominator] = display.split('/').map(Number);
        expect(denominator ?? 1).toBeLessThanOrEqual(limit);
        const approximate = denominator ? numerator / denominator : numerator;
        let nearestError = Infinity;
        for (let candidate = 1; candidate <= limit; candidate++) {
          const candidateValue = Math.round(value * candidate) / candidate;
          nearestError = Math.min(nearestError, Math.abs(candidateValue - value));
        }
        expect(Math.abs(approximate - value)).toBeLessThanOrEqual(nearestError + Number.EPSILON);
      }
    }
  });

  it('pads mandatory integer digits without counting grouping or fractional placeholders', () => {
    for (const [value, code, display] of [
      [42, '000000', '000042'],
      [1234567, '000000', '1234567'],
      [0, '000000000000', '000000000000'],
      [-0, '000', '-000'],
      [9.995, '000.00', '010.00'],
      [1.25, '000.0##', '001.25'],
      [12, '000,000.##', '000,012'],
      [12, '#,##000', '012'],
      [0.12, '000%', '012%'],
      [-42, '$000;($000);"None"', '($042)'],
      [0, '"ID "000;"Debit "000;"None"', 'None'],
      ['0042', '000000', '0042'],
    ] as const) {
      expect(formatValue(value, code), `${value} ${code}`).toBe(display);
      expect(isSupportedNumberFormat(code), code).toBe(true);
    }
    for (const code of ['0000000000000', '00-000', '0,00', '00000,,,,', '###'])
      expect(isSupportedNumberFormat(code), code).toBe(false);
    expect(formatValue(42, '0')).toBe('42');
    expect(formatValue(42, '0.00E+00')).toBe('4.20E+01');
  });

  it('takes trailing scaling commas into account before deciding grouping and rounding', () => {
    for (const [value, code, display] of [
      [1_234_500, '0.0," K"', '1234.5 K'],
      [1_234_500, '#,##0.0," K"', '1,234.5 K'],
      [12_200_000, '0.0,,"M"', '12.2M'],
      [12_200_000, '000.0,,"M"', '012.2M'],
      [1_200_000_000, '0.0,,,"B"', '1.2B'],
      [456.75, '0.00,%', '45.68%'],
      [12_300, '0","', '12300,'],
      [-1_234_500, '$#,##0.0," K";($#,##0.0," K");"—"', '($1,234.5 K)'],
      [0, '0.0," K";(0.0," K");"—"', '—'],
      [1_000_500, '0.000,,', '1.001'],
      [1_000_499.9999999999, '0.000,,', '1.000'],
      [-0, '0.00,', '-0.00'],
      [-Number.MIN_VALUE, '0.00,,,', '-0.00'],
      ['1,234', '0,', '1,234'],
    ] as const) {
      expect(isSupportedNumberFormat(code), code).toBe(true);
      expect(formatValue(value, code), `${value} ${code}`).toBe(display);
    }
    for (const code of ['0,,,,', '0,.00', '0.00%,', '0E+00,', '0,",'])
      expect(isSupportedNumberFormat(code), code).toBe(false);
  });

  it('selects conditional decimal formats by signed value before rounding or scaling', () => {
    const scaled = '[>=1000000]0.0,," M";[>=1000]0.0," K";0.00;"ID; "@';
    for (const [value, code, display] of [
      [999.999, scaled, '1000.00'],
      [1000, scaled, '1.0 K'],
      [999999.999, scaled, '1000.0 K'],
      [1_000_000, scaled, '1.0 M'],
      [12_345_678, scaled, '12.3 M'],
      [-1000, scaled, '1000.00'],
      ['0042', scaled, 'ID; 0042'],
      [null, scaled, ''],
      [true, scaled, 'TRUE'],
      [{ error: '#VALUE!' }, scaled, '#VALUE!'],
      [-1000, '[<=-1000](0.0," K");0.00', '(1.0 K)'],
      [-3.25, '[<0]$-0.00;0.00', '$-3.25'],
      [-0.25, '[<-.1]-0.0%;0%', '-25.0%'],
      [0, '[=0]"None; yet";0.00;@', 'None; yet'],
      [-0, '[=0]"None";0.00', 'None'],
      [4, '[>=1]"first";[>3]"second";0', 'first'],
      [0, '[<>0]0.0;"none"', 'none'],
      [1000, '[>= 1E3]0.0," K";0', '1.0 K'],
      [-5, '[>=1000]0.0," K"', '-5'],
      [3, '[>=1000]0.0," K";[<0](0)', '3'],
      ['0042', '[>=1000]0.0," K";0', '0042'],
    ] as const) {
      expect(isSupportedNumberFormat(code), code).toBe(true);
      expect(formatValue(value, code), `${String(value)} ${code}`).toBe(display);
    }
    for (const code of [
      '[>=]0',
      '[>=1e999]0',
      '[=1e-999]0',
      '[>=0x20]0',
      '[>=1,000]0',
      '[Blue][>0]0;0',
      '[>0][Red]0;0',
      '[>0]0;0;0',
      '[>0]0;[<0]0;[=0]0',
      '[>0]0;0;@@',
      '[>0]0;[<0]0;"unterminated',
    ])
      expect(isSupportedNumberFormat(code), code).toBe(false);
    expect(formatValue(-12, '[>0][Red]0;0')).toBe('-12');
  });

  it('keeps mandatory decimal digits and suppresses trailing optional zeros', () => {
    for (const [value, code, display] of [
      [1, '0.##', '1'],
      [-0.004, '0.##', '-0'],
      [0, '0.##', '0'],
      [1.2, '0.##', '1.2'],
      [1.999, '0.##', '2'],
      [1.236, '0.##', '1.24'],
      [1, '0.00', '1.00'],
      [1, '$0.00##', '$1.00'],
      [1, '0.0000', '1.0000'],
      [0.12, '0.##%', '12%'],
      [0.12125, '0.0##%', '12.125%'],
      [1234.56, '"Mass; "#,##0.00##" kg"', 'Mass; 1,234.56 kg'],
      [-1234.5, '0.##;(#,##0.##" kg");"—"', '(1,234.5 kg)'],
      [0, '0.##;(#,##0.##" kg");"—"', '—'],
      [0.000000000001, '0.############', '0.000000000001'],
    ] as const) {
      expect(isSupportedNumberFormat(code), code).toBe(true);
      expect(formatValue(value, code), `${value} ${code}`).toBe(display);
    }
    for (const code of ['0.#0', '0.#############', '0.000000000000#', '0.0#E+00', '0.'])
      expect(isSupportedNumberFormat(code), code).toBe(false);
    expect(formatValue(1234, '0.##E+00')).toBe('1234.00');
  });

  it('treats quoted decimal affixes as literal text in every numeric section', () => {
    const weight = '"Mass; "#,##0.00" kg";("Mass; "#,##0.00" kg");"No; mass"';
    for (const [value, code, display] of [
      [1234.5, weight, 'Mass; 1,234.50 kg'],
      [-1234.5, weight, '(Mass; 1,234.50 kg)'],
      [0, weight, 'No; mass'],
      [1.25, '0.00" days"', '1.25 days'],
      [-5, '"Lot "0.00" kg"', '-Lot 5.00 kg'],
      [0.125, '"Rate "0.0%" of goal"', 'Rate 12.5% of goal'],
      [5, '"0% $"0.0" %"', '0% $5.0 %'],
      [-5, '$0.00" USD";$-0.00" USD"', '$-5.00 USD'],
      [0, '"Lot "0;("Lot "0)', 'Lot 0'],
      ['text', weight, 'text'],
    ] as const) {
      expect(isSupportedNumberFormat(code), code).toBe(true);
      expect(formatValue(value, code)).toBe(display);
    }
    for (const code of ['0" kg', '0"x"0', '"x"@', '0"\\x"', '0" kg";[Red]0', '0"line\ntext"'])
      expect(isSupportedNumberFormat(code), code).toBe(false);
  });

  it('uses the selected decimal section while preserving unsupported formats as approximations', () => {
    const currency = '$#,##0.00;($#,##0.00);"—"';
    for (const [value, format, text] of [
      [1234.56, currency, '$1,234.56'],
      [-1234.56, currency, '($1,234.56)'],
      [-0.001, currency, '($0.00)'],
      [-0, currency, '—'],
      [0, '0.00;(0.0)', '0.00'],
      [-1.25, '0.00;(0.0)', '(1.3)'],
      [-0.125, '0.0%;(0.0%);0%', '(12.5%)'],
      [-5, '0;0', '5'],
      [-12.5, '$0.00;$-0.00', '$-12.50'],
      [-12.5, '$0.00;-$0.00', '-$12.50'],
      [0, '0;(0);"No; balance"', 'No; balance'],
      [0, '0;(0);0.00', '0.00'],
      [0, '0;(0);""', ''],
      ['label', currency, 'label'],
      [null, currency, ''],
    ] as const) {
      expect(isSupportedNumberFormat(format), format).toBe(true);
      expect(formatValue(value, format), `${value} ${format}`).toBe(text);
    }
    for (const code of ['0;[Red](0)', '0;(0', '0;(0);"bad\\"', '0;(0);0\n', '0;(0);'])
      expect(isSupportedNumberFormat(code), code).toBe(false);
    expect(formatValue(-1234.56, '$#,##0.00;[Red]($#,##0.00)')).toBe('-$1,234.56');
  });

  it('uses the fourth section for text and preserves all numeric sections', () => {
    const code = '0.00;(0.0);"None; yet";"Ref; "@" status"';
    for (const [value, display] of [
      [12.5, '12.50'],
      [-12.5, '(12.5)'],
      [0, 'None; yet'],
      ['0042', 'Ref; 0042 status'],
      ['Items; "@quoted"', 'Ref; Items; "@quoted" status'],
      [true, 'TRUE'],
      [null, ''],
      [{ error: '#N/A' }, '#N/A'],
    ] as const) {
      expect(isSupportedNumberFormat(code)).toBe(true);
      expect(formatValue(value, code)).toBe(display);
    }
    expect(formatValue('0042', '0;(0);0;@')).toBe('0042');
    expect(formatValue(12.5, '@')).toBe('12.5');
    expect(isSupportedNumberFormat('@')).toBe(true);
    for (const unsupported of [
      '0;(0);0;',
      '0;(0);0;@@',
      '0;(0);0;"@"',
      '0;(0);0;@;0',
      '0;(0);0;"unterminated@',
      '0;[Red](0);0;@',
    ]) {
      expect(isSupportedNumberFormat(unsupported), unsupported).toBe(false);
      expect(formatValue('0042', unsupported), unsupported).toBe('0042');
    }
  });

  it('formats finite percentage values even when multiplying by 100 would overflow', async () => {
    const value = 1e308;
    for (const format of ['0%', '0.00%', '#,##0%', '$#,##0.00%']) {
      const currency = format.startsWith('$'),
        grouping = format.includes(','),
        decimals = format.includes('.00') ? 2 : 0;
      for (const input of [value, -value, Number.MAX_VALUE, -Number.MAX_VALUE]) {
        let expected = new Intl.NumberFormat('en-US', {
          style: 'percent',
          useGrouping: grouping,
          minimumFractionDigits: decimals,
          maximumFractionDigits: decimals,
        }).format(input);
        if (currency)
          expected = expected.startsWith('-') ? '-$' + expected.slice(1) : '$' + expected;
        expect(formatValue(input, format)).toBe(expected);
        expect(expected).not.toContain('∞');
      }
    }
    let book = await createWorkbook();
    try {
      let range = book.getSheets()[0].range('A1');
      await range.setValues([[value]]);
      await range.setStyle({ numberFormat: '0%' });
      const expected = formatValue(value, '0%');
      expect(await range.getDisplayValues()).toEqual([[expected]]);
      expect(await copyText(range)).toBe(expected);
      await book.undo();
      await book.redo();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id);
      range = book.getSheets()[0].range('A1');
      expect(await range.getValues()).toEqual([[value]]);
      expect(await range.getDisplayValues()).toEqual([[expected]]);
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });
  it('recognizes only the declared display subset', () => {
    for (const code of [
      'General',
      '0',
      '0.00',
      '#,##0.00',
      '$0.00',
      '0.0%',
      'yyyy\\-mm\\-dd\\ hh:mm',
      'h:mm:ss',
      'm/d/yy',
      'm/d/yy h:mm',
    ])
      expect(isSupportedNumberFormat(code), code).toBe(true);
    for (const code of ['0;[Red]-0', 'd-mmm-yy', '0.##E+00', 'yyyy-mm-dd hh:mm AM/PM'])
      expect(isSupportedNumberFormat(code), code).toBe(false);
  });

  it('formats finite exponential extremes without rescaling the input', () => {
    expect(formatValue(Number.MAX_VALUE, '0.00E+0')).toBe('1.80E+308');
    expect(formatValue(Number.MIN_VALUE, '0.00E-0')).toBe('5.00E-324');
    expect(formatValue(-0, '0.00E+00')).toBe('0.00E+00');
    expect(isSupportedNumberFormat('0E\\-0')).toBe(false);
  });
});

describe('date and time presentation', () => {
  it('renders supported date-time and time patterns with rounding across midnight', () => {
    expect(formatValue(45293.5, 'yyyy-mm-dd hh:mm')).toBe('2024-01-02 12:00');
    expect(formatValue(45293.5, 'yyyy-mm-ddThh:mm')).toBe('2024-01-02T12:00');
    expect(formatValue(45293.999999, 'yyyy-mm-dd hh:mm')).toBe('2024-01-03 00:00');
    expect(formatValue(59.999999, 'yyyy-mm-dd hh:mm')).toBe('1900-02-29 00:00');
    expect(formatValue(60.5, 'yyyy-mm-dd hh:mm:ss')).toBe('1900-02-29 12:00:00');
    expect(formatValue(0.5, 'yyyy-mm-dd hh:mm', '1904')).toBe('1904-01-01 12:00');
    expect(formatValue(1.5, 'hh:mm')).toBe('12:00');
    expect(formatValue(0.5, 'h:mm:ss')).toBe('12:00:00');
    expect(formatValue(-0.5, 'hh:mm')).toBe('#####');
  });
  it('bounds the elapsed-time profile and preserves text and out-of-range values', () => {
    const code = '[H]\\:mm;@';
    expect(isSupportedNumberFormat(code)).toBe(true);
    expect(formatValue(1.25, code)).toBe('30:00');
    expect(formatValue('total', code)).toBe('total');
    expect(formatValue(-0.25 / 86400, '[s]')).toBe('0');
    expect(formatValue(Number.MAX_VALUE, '[h]:mm:ss')).toBe(String(Number.MAX_VALUE));
    for (const unsupported of ['[h]:mm AM/PM', '[h]:[m]', '[h]:mm;[Red]-[h]:mm', '[ss].0000']) {
      expect(isSupportedNumberFormat(unsupported), unsupported).toBe(false);
    }
  });
  it('keeps datetime display and clipboard text after undo and reopen', async () => {
    let book = await createWorkbook();
    try {
      let range = book.getSheets()[0].range('A1');
      await range.setValues([[45293.5]]);
      await range.setStyle({ numberFormat: 'yyyy-mm-dd hh:mm' });
      expect(await range.getDisplayValues()).toEqual([['2024-01-02 12:00']]);
      expect(await copyText(range)).toBe('2024-01-02 12:00');
      await book.undo();
      await book.redo();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id);
      range = book.getSheets()[0].range('A1');
      expect(await range.getValues()).toEqual([[45293.5]]);
      expect(await range.getDisplayValues()).toEqual([['2024-01-02 12:00']]);
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });
});

it('pins independent LibreOffice date-time observations and their known differences', async () => {
  const { readFileSync } = await import('node:fs');
  const { createHash } = await import('node:crypto');
  const { parseDelimited } = await import('@opensheetjs/formats');
  const root = new URL('../benchmarks/', import.meta.url);
  const report = JSON.parse(readFileSync(new URL('datetime-format-2026-10-31.json', root), 'utf8'));
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[]) {
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  }
  for (const result of report.results as {
    system: '1900' | '1904';
    comparisons: {
      value: number;
      format: string;
      opensheet: string;
      reader: string;
      agrees: boolean;
    }[];
  }[]) {
    const csv = readFileSync(new URL(report.artifacts[`${result.system}csv`].file, root), 'utf8');
    expect(parseDelimited(csv).map((row) => row[0])).toEqual(
      result.comparisons.map((item) => item.reader),
    );
    expect(
      result.comparisons.map((item) => formatValue(item.value, item.format, result.system)),
    ).toEqual(result.comparisons.map((item) => item.opensheet));
  }
  expect(
    report.results.map((result: { comparisons: { agrees: boolean }[] }) =>
      result.comparisons.map((item) => item.agrees),
    ),
  ).toEqual([
    [true, false, true, false],
    [true, false, true, true],
  ]);
});

it('renders common slash dates and date-times including 1900 serial boundaries', () => {
  for (const [value, format, expected] of [
    [0, 'm/d/yy', '1/0/00'],
    [59, 'm/d/yy', '2/28/00'],
    [60, 'mm/dd/yyyy', '02/29/1900'],
    [61, 'm/d/yy', '3/1/00'],
    [45293.5, 'm/d/yy h:mm', '1/2/24 12:00'],
    [45293.999999, 'm/d/yy h:mm', '1/3/24 0:00'],
    [0, 'yyyy-mm-dd', '1900-01-00'],
  ] as const)
    expect(formatValue(value, format), `${value} ${format}`).toBe(expected);
  expect(formatValue(0, 'm/d/yy', '1904')).toBe('1/1/04');
});

it('documents SheetJS SSF date/time boundary differences', async () => {
  const XLSX = await import('xlsx');
  const differences: unknown[] = [];
  for (const system of ['1900', '1904'] as const) {
    for (const format of [
      'yyyy-mm-dd',
      'm/d/yy',
      'mm/dd/yyyy',
      'm/d/yy h:mm',
      'yyyy-mm-dd hh:mm:ss',
      'hh:mm',
    ]) {
      for (const value of [0, 0.5, 59, 59.999999, 60, 61, 45293.5, 45293.999999]) {
        const actual = formatValue(value, format, system);
        const reference = XLSX.SSF.format(format, value, { date1904: system === '1904' });
        if (actual !== reference) differences.push({ system, format, value, actual, reference });
      }
    }
  }
  expect(differences).toEqual([
    {
      system: '1904',
      format: 'm/d/yy h:mm',
      value: 59.999999,
      actual: '3/1/04 0:00',
      reference: '2/29/00 0:00',
    },
    {
      system: '1904',
      format: 'm/d/yy h:mm',
      value: 45293.999999,
      actual: '1/4/28 0:00',
      reference: '1/3/24 0:00',
    },
    {
      system: '1904',
      format: 'yyyy-mm-dd hh:mm:ss',
      value: 59.999999,
      actual: '1904-03-01 00:00:00',
      reference: '1900-02-29 00:00:00',
    },
    {
      system: '1904',
      format: 'yyyy-mm-dd hh:mm:ss',
      value: 45293.999999,
      actual: '2028-01-04 00:00:00',
      reference: '2024-01-03 00:00:00',
    },
  ]);
});

it('records LibreOffice slash-date display differences with hash-pinned artifacts', async () => {
  const { readFileSync } = await import('node:fs');
  const { createHash } = await import('node:crypto');
  const { parseDelimited } = await import('@opensheetjs/formats');
  const root = new URL('../benchmarks/', import.meta.url);
  const report = JSON.parse(
    readFileSync(new URL('datetime-format-2026-10-31-slash.json', root), 'utf8'),
  );
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  for (const result of report.results as {
    system: '1900' | '1904';
    comparisons: { value: number; format: string; opensheet: string; reader: string }[];
  }[]) {
    const csv = readFileSync(new URL(report.artifacts[`${result.system}csv`].file, root), 'utf8');
    expect(parseDelimited(csv).map((row) => row[0])).toEqual(
      result.comparisons.map((item) => item.reader),
    );
    expect(
      result.comparisons.map((item) => formatValue(item.value, item.format, result.system)),
    ).toEqual(result.comparisons.map((item) => item.opensheet));
  }
  expect(
    report.results.map((result: { comparisons: { agrees: boolean }[] }) =>
      result.comparisons.map((item) => item.agrees),
    ),
  ).toEqual([
    [true, false, true, false, false, false, false, false],
    [true, false, true, true, false, true, false, false],
  ]);
});

it('keeps numeric formatting equivalent to the uncached Intl options', () => {
  const values = [-1234567.125, -0, 0, 0.000001, 1.005, 1234567.891, 1e20];
  for (let digits = 0; digits <= 12; digits++) {
    for (const grouping of [false, true]) {
      const pattern = (grouping ? '#,##0' : '0') + (digits ? '.' + '0'.repeat(digits) : '');
      for (const value of values) {
        const expected = value.toLocaleString('en-US', {
          minimumFractionDigits: digits,
          maximumFractionDigits: digits,
          useGrouping: grouping,
        });
        expect(formatValue(value, pattern), `${pattern} ${value}`).toBe(expected);
      }
    }
  }
});

it('places the sign before currency for negative values, including rounded negative zero', () => {
  for (const [value, format, expected] of [
    [-1234.56, '$0.00', '-$1234.56'],
    [-1234.56, '$#,##0.00', '-$1,234.56'],
    [-0, '$0.00', '-$0.00'],
    [-0.001, '$0.00', '-$0.00'],
    [1234.56, '$#,##0.00', '$1,234.56'],
    [-0.125, '$0.0%', '-$12.5%'],
  ] as const)
    expect(formatValue(value, format)).toBe(expected);
});

it('preserves negative currency presentation through clipboard, undo and reopen', async () => {
  let book = await createWorkbook();
  try {
    let range = book.getSheets()[0].range('A1');
    await range.setValues([[-1234.56]]);
    await range.setStyle({ numberFormat: '$#,##0.00' });
    expect(await range.getDisplayValues()).toEqual([['-$1,234.56']]);
    expect(await copyText(range)).toBe('-$1,234.56');
    await book.undo();
    await book.redo();
    const id = book.id;
    await book.close();
    book = await openWorkbook(id);
    range = book.getSheets()[0].range('A1');
    expect(await range.getDisplayValues()).toEqual([['-$1,234.56']]);
    expect(await copyText(range)).toBe('-$1,234.56');
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});

it.each([
  ['numeric-format-2026-10-31.json', [true, true, false, true, true, true, true, true]],
  ['numeric-format-sections-2026-12-03.json', Array<boolean>(12).fill(true)],
  ['datetime-format-elapsed-2026-12-03.json', Array<boolean>(14).fill(true)],
  ['numeric-format-exponential-2026-12-03.json', Array<boolean>(13).fill(true)],
  [
    'numeric-format-fractions-2026-12-13.json',
    Array.from({ length: 28 }, (_, index) => ![21, 23, 24, 26].includes(index)),
  ],
] as const)('pins independent display observations in %s', async (name, agreement) => {
  const { readFileSync } = await import('node:fs');
  const { createHash } = await import('node:crypto');
  const { parseDelimited } = await import('@opensheetjs/formats');
  const root = new URL('../benchmarks/', import.meta.url);
  const report = JSON.parse(readFileSync(new URL(name, root), 'utf8'));
  for (const artifact of Object.values(report.artifacts) as { file: string; sha256: string }[])
    expect(
      createHash('sha256')
        .update(readFileSync(new URL(artifact.file, root)))
        .digest('hex'),
    ).toBe(artifact.sha256);
  for (const result of report.results as {
    system: '1900' | '1904';
    comparisons: {
      value: number;
      format: string;
      opensheet: string;
      reader: string;
      agrees: boolean;
    }[];
  }[]) {
    const csv = readFileSync(new URL(report.artifacts[`${result.system}csv`].file, root), 'utf8');
    expect(parseDelimited(csv).map((row) => row[0])).toEqual(
      result.comparisons.map((item) => item.reader),
    );
    expect(
      result.comparisons.map((item) => formatValue(item.value, item.format, result.system)),
    ).toEqual(result.comparisons.map((item) => item.opensheet));
    expect(result.comparisons.map((item) => item.opensheet === item.reader)).toEqual(
      result.comparisons.map((item) => item.agrees),
    );
    expect(result.comparisons.map((item) => item.agrees)).toEqual(agreement);
  }
});
