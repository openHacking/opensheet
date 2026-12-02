import { OpenSheetError, type ValidationRule } from '@opensheetjs/core';

const kinds = {
  number: 'Number',
  date: 'Date (serial)',
  textLength: 'Text length',
  list: 'List',
  formula: 'Custom formula',
};
const comparisons = {
  eq: 'Equals',
  neq: 'Does not equal',
  gt: 'Greater than',
  gte: 'At least',
  lt: 'Less than',
  lte: 'At most',
  between: 'Between',
  notBetween: 'Outside range',
};
type ListValue = Extract<ValidationRule, { kind: 'list' }>['values'][number];

export function describeValidationRule(rule: ValidationRule) {
  const kind = kinds[rule.kind];
  if (rule.kind === 'list')
    return `${kind} · ${JSON.stringify(rule.values[0]).slice(0, 24)}${rule.values.length > 1 ? '…' : ''}`;
  if (rule.kind === 'formula') return `${kind} · =${rule.expression.slice(0, 40)}`;
  return `${kind} · ${comparisons[rule.operator]} ${rule.first}${rule.second === undefined ? '' : ` and ${rule.second}`}`;
}

function select(options: Record<string, string>) {
  const control = document.createElement('select');
  for (const [value, label] of Object.entries(options)) control.add(new Option(label, value));
  return control;
}

export function labeledValidationField(text: string, control: HTMLElement) {
  const label = document.createElement('label');
  label.append(text, control);
  return label;
}

function listFields() {
  const field = document.createElement('fieldset');
  const legend = document.createElement('legend');
  legend.textContent = 'Allowed values';
  const rows = document.createElement('div');
  const add = document.createElement('button');
  add.type = 'button';
  add.textContent = 'Add value';
  field.append(legend, rows, add);
  const items: Array<{ read: () => ListValue }> = [];
  function append(initial: ListValue) {
    const row = document.createElement('div');
    row.className = 'sort-level';
    const type = select({ string: 'Text', number: 'Number', boolean: 'Boolean' });
    type.setAttribute('aria-label', 'List value type');
    const text = document.createElement('textarea');
    text.rows = 1;
    text.maxLength = 32768;
    text.setAttribute('aria-label', 'List text');
    const number = document.createElement('input');
    number.type = 'number';
    number.step = 'any';
    number.required = true;
    number.setAttribute('aria-label', 'List number');
    const boolean = select({ true: 'TRUE', false: 'FALSE' });
    boolean.setAttribute('aria-label', 'List boolean');
    const remove = document.createElement('button');
    remove.type = 'button';
    remove.textContent = 'Remove value';
    type.value = typeof initial;
    if (typeof initial === 'string') text.value = initial;
    const displayedText = text.value;
    if (typeof initial === 'number') number.value = Object.is(initial, -0) ? '-0' : String(initial);
    if (typeof initial === 'boolean') boolean.value = String(initial);
    const update = () => {
      text.hidden = text.disabled = type.value !== 'string';
      number.hidden = number.disabled = type.value !== 'number';
      boolean.hidden = boolean.disabled = type.value !== 'boolean';
    };
    type.onchange = update;
    update();
    const item = {
      read: () =>
        type.value === 'number'
          ? number.valueAsNumber
          : type.value === 'boolean'
            ? boolean.value === 'true'
            : typeof initial === 'string' && text.value === displayedText
              ? initial
              : text.value,
    };
    items.push(item);
    remove.onclick = () => {
      items.splice(items.indexOf(item), 1);
      row.remove();
      add.disabled = false;
      add.focus();
    };
    add.disabled = items.length >= 1000;
    row.append(type, text, number, boolean, remove);
    rows.append(row);
    return type;
  }
  add.onclick = () => append('').focus();
  return {
    field,
    load(values: readonly ListValue[]) {
      rows.replaceChildren();
      items.length = 0;
      for (const value of values) append(value);
    },
    read() {
      const values = items.map(({ read }) => read());
      if (!values.length)
        throw new OpenSheetError('INVALID_ARGUMENT', 'Add at least one list value.');
      return values;
    },
  };
}

export function validationRuleFields() {
  const element = document.createElement('div');
  element.className = 'sort-form';
  const type = select(kinds);
  const operator = select(comparisons);
  const first = document.createElement('input');
  const second = document.createElement('input');
  for (const input of [first, second]) {
    input.type = 'number';
    input.step = 'any';
    input.required = true;
  }
  const firstLabel = labeledValidationField('Value', first);
  const secondLabel = labeledValidationField('Upper bound', second);
  const bounds = document.createElement('fieldset');
  bounds.className = 'sort-form';
  bounds.append(labeledValidationField('Condition', operator), firstLabel, secondLabel);

  const formula = document.createElement('textarea');
  formula.rows = 2;
  formula.required = true;
  formula.maxLength = 4097;
  formula.spellcheck = false;
  const expression = document.createElement('fieldset');
  expression.append(labeledValidationField('Formula', formula));
  const list = listFields();
  const allowBlank = document.createElement('input');
  allowBlank.type = 'checkbox';
  const policy = select({
    reject: 'Reject invalid entries',
    warn: 'Warn and ask for confirmation',
  });
  element.append(
    labeledValidationField('Rule type', type),
    bounds,
    expression,
    list.field,
    labeledValidationField('Allow blank cells', allowBlank),
    labeledValidationField('On invalid input', policy),
  );
  const hasUpper = () => operator.value === 'between' || operator.value === 'notBetween';
  function update() {
    list.field.hidden = list.field.disabled = type.value !== 'list';
    expression.hidden = expression.disabled = type.value !== 'formula';
    bounds.hidden = bounds.disabled = !expression.hidden || !list.field.hidden;
    secondLabel.hidden = second.disabled = !hasUpper();
    firstLabel.firstChild!.textContent = hasUpper() ? 'Lower bound' : 'Value';
    for (const input of [first, second]) {
      input.step = type.value === 'textLength' ? '1' : 'any';
      if (type.value === 'textLength') input.min = '0';
      else input.removeAttribute('min');
    }
  }
  type.onchange = operator.onchange = update;
  let loadedFormula: { displayed: string; expression: string } | undefined;
  return {
    element,
    load(rule: ValidationRule) {
      type.value = rule.kind;
      policy.value = rule.policy;
      allowBlank.checked = rule.allowBlank;
      if (rule.kind === 'list') list.load(rule.values);
      else list.load(['']);
      formula.value = rule.kind === 'formula' ? '=' + rule.expression : '';
      loadedFormula =
        rule.kind === 'formula'
          ? { displayed: formula.value, expression: rule.expression }
          : undefined;
      if (rule.kind === 'number' || rule.kind === 'date' || rule.kind === 'textLength') {
        operator.value = rule.operator;
        first.value = String(rule.first);
        second.value = rule.second === undefined ? '' : String(rule.second);
      } else {
        operator.value = 'gte';
        first.value = '';
        second.value = '';
      }
      update();
    },
    read(): ValidationRule {
      const kind = type.value as ValidationRule['kind'];
      const common = {
        policy: policy.value as ValidationRule['policy'],
        allowBlank: allowBlank.checked,
      };
      if (kind === 'list') return { ...common, kind, values: list.read() };
      if (kind === 'formula') {
        const expression =
          loadedFormula?.displayed === formula.value
            ? loadedFormula.expression
            : formula.value.trim().replace(/^=/, '');
        if (!expression.trim()) throw new OpenSheetError('INVALID_ARGUMENT', 'Enter a formula.');
        return { ...common, kind, expression };
      }
      const lower = first.valueAsNumber;
      const upper = second.valueAsNumber;
      if (hasUpper() && lower > upper)
        throw new OpenSheetError(
          'INVALID_ARGUMENT',
          'Lower bound must not exceed the upper bound.',
        );
      return {
        ...common,
        kind,
        operator: operator.value as keyof typeof comparisons,
        first: lower,
        ...(hasUpper() ? { second: upper } : {}),
      };
    },
  };
}
