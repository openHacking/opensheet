import { describe, expect, it } from 'vitest';
import { formulaHelp, formulaNameSpanAt, functionDefinitions } from '@opensheetjs/formula';

it('finds a name completion token without changing its worksheet qualifier or suffix', () => {
  const source = `=SUM('O''Brien'!TargetDraft)+A1`;
  const start = source.indexOf('TargetDraft');
  expect(formulaNameSpanAt(source, start + 3)).toEqual({
    sheet: "O'Brien",
    start,
    end: start + 11,
    name: 'TargetDraft',
    prefix: 'Tar',
  });
  expect(formulaNameSpanAt('=R', 2)?.prefix).toBe('R');
  const long = '=' + 'A1+'.repeat(70) + 'Target';
  expect(formulaNameSpanAt(long, long.length)?.prefix).toBe('Target');
  for (const [text, cursor] of [
    ['="Target"', 4],
    ['=A12', 3],
    ['=Target(1)', 4],
    ['=A1 Target', 8],
  ] as const)
    expect(formulaNameSpanAt(text, cursor)).toBeUndefined();
});

describe('incomplete formula help', () => {
  it('repeats SWITCH value and result hints with an optional final default', () => {
    expect(formulaHelp('=SWI').completion?.functions.map(({ name }) => name)).toEqual(['SWITCH']);
    for (const [expression, parameter] of [
      ['=SWITCH(A1,1,"first",', 'value'],
      ['=SWITCH(A1,1,"first",2,', 'result'],
    ]) {
      const call = formulaHelp(expression).call!;
      expect(call.definition.signature.slice(call.parameter!.start, call.parameter!.end)).toBe(
        parameter,
      );
      expect(call.definition.description).toContain('optional final default');
    }
  });
  it('completes a token at the cursor using the evaluator registry', () => {
    const help = formulaHelp('=suMM(1)', 3);
    expect(help.completion?.start).toBe(1);
    expect(help.completion?.end).toBe(5);
    expect(help.completion?.functions.map((entry) => entry.name)).toEqual([
      'SUBSTITUTE',
      'SUM',
      'SUMIF',
      'SUMIFS',
      'SUMPRODUCT',
      'SUMSQ',
    ]);
    expect(help.completion?.functions[0]).toBe(
      functionDefinitions.find((entry) => entry.name === 'SUBSTITUTE'),
    );
  });
  it('tracks nested calls and ignores quoted commas and escaped quotes', () => {
    expect(formulaHelp('=IF(SUM(1,2),"a,""b",').call).toMatchObject({
      definition: { name: 'IF' },
      argument: 2,
    });
    expect(formulaHelp('=SUM(1,ROUND(2,').call).toMatchObject({
      definition: { name: 'ROUND' },
      argument: 1,
    });
    expect(formulaHelp("=SUM('Sheet, one'!A1,").call?.argument).toBe(1);
    expect(formulaHelp('=SUM((1+2),').call?.argument).toBe(1);
  });
  it.each([
    ['=XLOOKUP(2,A1:A3,B1:B3,,,', '[searchMode]'],
    ['=SUM(1,2,3,', 'value'],
    ['=SUMPRODUCT(A1:A2,B1:B2,', '[array2]'],
    ['=IFS(FALSE,1,', 'test'],
    ['=SUMIFS(A1,B1,"a,b",', 'criteriaRange'],
    ['=SUMIFS(A1,B1,"a,b",C1,', 'criterion'],
    ['=IF(TRUE,ROUND(1,', 'digits'],
    ['=TODAY(', undefined],
    ['=ROUND(1,2,', undefined],
    ['=COUNTIFS(' + 'A1,1,'.repeat(127), undefined],
  ])('identifies the supported signature parameter at %s', (source, expected) => {
    const call = formulaHelp(source).call!;
    const { signature } = call.definition;
    const { parameter } = call;
    expect(parameter && signature.slice(parameter.start, parameter.end)).toBe(expected);
  });
  it('does not suggest functions inside text or qualified sheet references', () => {
    for (const input of ['SUM', '=CONCAT("SU', "='SU", '=Sheet!SU', '=42SU'])
      expect(formulaHelp(input).completion).toBeUndefined();
    expect(formulaHelp('=SUM(1)').call).toBeUndefined();
  });
  it('bounds input and rejects invalid cursor offsets without evaluating', () => {
    expect(formulaHelp('=' + 'S'.repeat(32767))).toEqual({});
    for (const offset of [-1, 0, 20, NaN, 1.5]) expect(formulaHelp('=SUM', offset)).toEqual({});
    expect(formulaHelp('=IF(1/0,SUM').completion?.functions[0]?.name).toBe('SUM');
  });
});
