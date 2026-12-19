import {
  assert,
  columnName,
  printCellErrorsSchema,
  parseAddress,
  printFirstPageNumberSchema,
  printHeaderFooterSchema,
  printPageLimitsSchema,
  rangeAddress,
  type PrintSettings,
  type Selection,
} from '@opensheetjs/core';
import type { OpenSheet } from 'opensheet';
import { defaultPrintMarginInches, exportPrint } from '@opensheetjs/formats';
import { $ } from './dom.js';
import type { Feedback } from './feedback.js';

function field(title: string, control: HTMLInputElement | HTMLSelectElement) {
  const label = document.createElement('label');
  label.append(title, control);
  return label;
}

function input(value: string, placeholder: string, maxLength = 32) {
  const element = document.createElement('input');
  element.value = value;
  element.placeholder = placeholder;
  element.maxLength = maxLength;
  return element;
}

function checkbox(checked: boolean) {
  const control = document.createElement('input');
  control.type = 'checkbox';
  control.checked = checked;
  return control;
}

function select<T extends string>(values: readonly T[], initial: T) {
  const control = document.createElement('select');
  for (const value of values)
    control.add(new Option(value === 'letter' ? 'Letter' : value, value, false, value === initial));
  return control;
}

const rowPosition = (value: string) => parseAddress(`A${value}`).row;
const columnPosition = (value: string) => parseAddress(`${value}1`).column;
const rowName = (index: number) => String(index + 1);
const marginSides = [
  ['top', 'Top'],
  ['right', 'Right'],
  ['bottom', 'Bottom'],
  ['left', 'Left'],
] as const;

function repeat(input: HTMLInputElement, position: (value: string) => number) {
  if (!input.value.trim()) return;
  const [first, last, ...rest] = input.value.split(':').map((value) => value.trim());
  assert(!rest.length, 'INVALID_RANGE', 'Enter a title span such as 1:2 or A:B');
  const start = position(first);
  const end = position(last ?? first);
  assert(start <= end, 'INVALID_RANGE', 'Enter the first title position before the last');
  return [start, end + 1] as [number, number];
}

function formatRepeat(span: [number, number] | undefined, label: (index: number) => string) {
  return span ? `${label(span[0])}:${label(span[1] - 1)}` : '';
}

export function showPrintDialog(
  app: OpenSheet,
  selection: Selection,
  selectedOnly: boolean,
  { modal, notice }: Pick<Feedback, 'modal' | 'notice'>,
  download: (text: string) => void,
) {
  const book = app.getWorkbook();
  const sheet = book.getSheetById(selection.sheetId);
  if (!sheet) return;
  const revision = book.revision;
  const previous = sheet.getPrintSettings();
  const saved = selectedOnly ? undefined : previous;
  const area = input(
    selectedOnly ? rangeAddress(selection) : saved?.range ? rangeAddress(saved.range) : '',
    'Used range',
  );
  const paper = select(['A4', 'A5', 'letter'] as const, previous?.paper ?? 'A4');
  const orientation = select(
    ['portrait', 'landscape'] as const,
    previous?.orientation ?? 'portrait',
  );
  const pageOrder = document.createElement('select');
  pageOrder.add(new Option('Across, then down', 'overThenDown'));
  pageOrder.add(new Option('Down, then across', 'downThenOver'));
  pageOrder.value = previous?.pageOrder ?? 'overThenDown';
  const startPage = input(previous?.firstPageNumber?.toString() ?? '', 'Automatic');
  startPage.inputMode = 'numeric';
  const cellErrors = document.createElement('select');
  cellErrors.add(new Option('As shown', 'displayed'));
  cellErrors.add(new Option('Blank', 'blank'));
  cellErrors.add(new Option('Double dash', 'dash'));
  cellErrors.add(new Option('#N/A', 'NA'));
  cellErrors.value = previous?.cellErrors ?? 'displayed';
  const scaling = document.createElement('select');
  scaling.add(new Option('Fixed percentage', 'fixed'));
  scaling.add(new Option('Fit to width', 'fit-width'));
  scaling.add(new Option('Fit to height', 'fit-height'));
  scaling.add(new Option('Fit to one page', 'fit-page'));
  scaling.add(new Option('Fit to page limits', 'limits'));
  const savedLimits = typeof previous?.scale === 'object' ? previous.scale : undefined;
  scaling.value = savedLimits
    ? 'limits'
    : typeof previous?.scale === 'string'
      ? previous.scale
      : 'fixed';
  const scale = input(typeof previous?.scale === 'number' ? String(previous.scale) : '100', '100');
  scale.inputMode = 'decimal';
  const scaleField = field('Scale (%)', scale);
  const wide = input(savedLimits?.pagesWide ? String(savedLimits.pagesWide) : '', 'Automatic');
  const tall = input(savedLimits?.pagesTall ? String(savedLimits.pagesTall) : '', 'Automatic');
  wide.inputMode = tall.inputMode = 'numeric';
  const wideField = field('Pages wide', wide);
  const tallField = field('Pages tall', tall);
  const updateScaling = () => {
    scaleField.style.display = scaling.value === 'fixed' ? '' : 'none';
    scale.disabled = scaling.value !== 'fixed';
    wideField.style.display = tallField.style.display = scaling.value === 'limits' ? '' : 'none';
    wide.disabled = tall.disabled = scaling.value !== 'limits';
  };
  updateScaling();
  scaling.addEventListener('change', updateScaling);
  const rows = input(formatRepeat(saved?.repeatRows, rowName), '1:2');
  const columns = input(formatRepeat(saved?.repeatColumns, columnName), 'A:B');
  const rowBreaks = input(saved?.rowBreaks?.map(rowName).join(', ') ?? '', '12, 24', 1600);
  const columnBreaks = input(saved?.columnBreaks?.map(columnName).join(', ') ?? '', 'C, F', 1600);
  const margins = marginSides.map(([side, label]) => {
    const existing = previous?.margins?.[side];
    const control = input(existing === undefined ? '' : String(existing), 'Default');
    control.inputMode = 'decimal';
    return { control, label };
  });
  const gridLines = checkbox(previous?.appearance?.gridLines ?? true);
  const blackAndWhite = checkbox(previous?.blackAndWhite ?? false);
  const headings = checkbox(previous?.appearance?.headings ?? false);
  const horizontalCentered = checkbox(previous?.appearance?.horizontalCentered ?? false);
  const verticalCentered = checkbox(previous?.appearance?.verticalCentered ?? false);
  const parseBreaks = (control: HTMLInputElement, position: (value: string) => number) =>
    control.value.trim()
      ? control.value.split(',').map((value) => position(value.trim()))
      : undefined;

  const form = document.createElement('form');
  form.className = 'sort-form annotation-form';
  const grid = document.createElement('div');
  grid.className = 'print-settings-fields';
  grid.append(
    field('Print area', area),
    field('Paper', paper),
    field('Orientation', orientation),
    field('Scaling', scaling),
    scaleField,
    wideField,
    tallField,
    field('Page order', pageOrder),
    field('First page number', startPage),
    field('Print cell errors as', cellErrors),
    field('Repeat rows', rows),
    field('Repeat columns', columns),
    field('Break before rows', rowBreaks),
    field('Break before columns', columnBreaks),
    ...margins.map(({ control, label }) => field(`${label} margin (in)`, control)),
  );
  const appearanceFields = document.createElement('div');
  appearanceFields.className = 'print-appearance-fields';
  appearanceFields.append(
    field('Gridlines', gridLines),
    field('Black and white', blackAndWhite),
    field('Row and column headings', headings),
    field('Center horizontally', horizontalCentered),
    field('Center vertically', verticalCentered),
  );
  const printText = document.createElement('details');
  const printTextTitle = document.createElement('summary');
  printTextTitle.textContent = 'Header and footer';
  printText.open = previous?.headerFooter !== undefined;
  const pageTextFields = (
    savedText: Pick<NonNullable<PrintSettings['headerFooter']>, 'header' | 'footer'> | undefined,
    prefix = '',
  ) => {
    const fields = document.createElement('div');
    fields.className = 'print-settings-fields';
    const bands = (['header', 'footer'] as const).map((band) => {
      const controls = (['left', 'center', 'right'] as const).map((side) => {
        const control = input(savedText?.[band]?.[side] ?? '', '', 255);
        const title = prefix
          ? `${prefix} ${side} ${band}`
          : `${side[0].toUpperCase()}${side.slice(1)} ${band}`;
        fields.append(field(title, control));
        return [side, control] as const;
      });
      return { band, controls };
    });
    const read = () =>
      Object.fromEntries(
        bands.flatMap(({ band, controls }) => {
          const entries = controls
            .filter(([, control]) => control.value !== '')
            .map(([side, control]) => [side, control.value]);
          return entries.length ? [[band, Object.fromEntries(entries)]] : [];
        }),
      );
    return { fields, read };
  };
  const standardText = pageTextFields(previous?.headerFooter);
  const variants = (
    [
      ['first', 'Different first page', 'First page'],
      ['even', 'Different even pages', 'Even page'],
    ] as const
  ).map(([variant, label, prefix]) => {
    const savedText = previous?.headerFooter?.[variant];
    const enabled = checkbox(savedText?.enabled === true);
    const text = pageTextFields(savedText, prefix);
    const updateVisibility = () => {
      text.fields.hidden = !enabled.checked;
    };
    updateVisibility();
    enabled.addEventListener('change', updateVisibility);
    const toggle = document.createElement('div');
    toggle.className = 'print-appearance-fields';
    toggle.append(field(label, enabled));
    return { variant, enabled, text, toggle };
  });
  const help = document.createElement('p');
  help.textContent =
    'Use &P for page number, &N for total pages, &A for worksheet name, and && for an ampersand.';
  const alignWithMargins = checkbox(previous?.headerFooter?.alignWithMargins !== false);
  const scaleWithDoc = checkbox(previous?.headerFooter?.scaleWithDoc !== false);
  const textOptions = document.createElement('div');
  textOptions.className = 'print-appearance-fields';
  textOptions.append(
    field('Align with margins', alignWithMargins),
    field('Scale with sheet', scaleWithDoc),
  );
  printText.append(printTextTitle, help, standardText.fields);
  for (const { toggle, text } of variants) printText.append(toggle, text.fields);
  printText.append(textOptions);

  const actions = document.createElement('div');
  actions.className = 'sort-level';
  const save = document.createElement('button');
  save.type = 'submit';
  save.textContent = 'Save settings';
  save.disabled = book.isReadOnly;
  const exportButton = document.createElement('button');
  exportButton.type = 'button';
  exportButton.textContent = 'Download print layout';
  actions.append(save, exportButton);
  const status = document.createElement('p');
  status.setAttribute('role', 'alert');
  form.append(grid, appearanceFields, printText, actions, status);
  const dialog = $<HTMLDialogElement>('dialog');
  const isOpen = () => form.isConnected && dialog.open;
  const check = () => {
    assert(isOpen(), 'ABORTED', 'Print layout closed');
    assert(
      app.getWorkbook() === book && book.revision === revision,
      'REVISION_CONFLICT',
      'Workbook changed. Reopen Print layout.',
    );
    assert(!app.hasDraft && !book.persistenceState.pending, 'BUSY', 'Wait for saving to finish');
  };
  const submit = async (persist: boolean) => {
    try {
      check();
      const mode = scaling.value;
      let printScale: NonNullable<PrintSettings['scale']>;
      if (mode === 'limits') {
        const count = (control: HTMLInputElement) => {
          const value = control.value.trim();
          return /^\d*$/.test(value) ? Number(value) : NaN;
        };
        const pagesWide = count(wide);
        const pagesTall = count(tall);
        if (pagesWide === 1 && pagesTall === 1) printScale = 'fit-page';
        else if (pagesWide === 1 && pagesTall === 0) printScale = 'fit-width';
        else if (pagesWide === 0 && pagesTall === 1) printScale = 'fit-height';
        else {
          const limits = printPageLimitsSchema.safeParse({ pagesWide, pagesTall });
          assert(
            limits.success,
            'INVALID_ARGUMENT',
            'Enter page limits from 1 to 200. Leave one dimension blank for automatic.',
          );
          printScale = limits.data;
        }
      } else if (mode === 'fit-width' || mode === 'fit-height' || mode === 'fit-page') {
        printScale = mode;
      } else {
        printScale = Number(scale.value);
        assert(
          printScale >= 60 && printScale <= 150,
          'INVALID_ARGUMENT',
          'Enter a scale from 60 to 150 percent',
        );
      }
      const repeatRows = repeat(rows, rowPosition);
      const repeatColumns = repeat(columns, columnPosition);
      const afterRows = parseBreaks(rowBreaks, rowPosition);
      const afterColumns = parseBreaks(columnBreaks, columnPosition);
      const range = area.value.trim() ? sheet.range(area.value).bounds : undefined;
      const marginInputs = margins.map(({ control }) => control.value.trim());
      const [top, right, bottom, left] = marginInputs.map((value) =>
        value === '' ? defaultPrintMarginInches : Number(value),
      );
      assert(
        [top, right, bottom, left].every((value) => Number.isFinite(value) && value >= 0),
        'INVALID_ARGUMENT',
        'Enter nonnegative margins in inches',
      );
      const appearance = {
        gridLines: gridLines.checked,
        headings: headings.checked,
        horizontalCentered: horizontalCentered.checked,
        verticalCentered: verticalCentered.checked,
      };
      const text = standardText.read();
      for (const { variant, enabled, text: variantText } of variants) {
        const page = variantText.read();
        if (enabled.checked || Object.keys(page).length)
          text[variant] = { ...page, enabled: enabled.checked };
      }
      const headerFooter = printHeaderFooterSchema.safeParse({
        ...text,
        ...(!alignWithMargins.checked && { alignWithMargins: false }),
        ...(!scaleWithDoc.checked && { scaleWithDoc: false }),
      });
      assert(
        headerFooter.success,
        'INVALID_ARGUMENT',
        headerFooter.error?.issues[0]?.message ?? 'Invalid print header or footer',
      );
      const firstPageInput = startPage.value.trim();
      const firstPage = printFirstPageNumberSchema
        .optional()
        .safeParse(
          firstPageInput === ''
            ? undefined
            : /^\d+$/.test(firstPageInput)
              ? Number(firstPageInput)
              : NaN,
        );
      assert(
        firstPage.success,
        'INVALID_ARGUMENT',
        'Enter a whole first page number from 0 to 4,294,967,295 or leave it blank',
      );
      const errorDisplay = printCellErrorsSchema.parse(cellErrors.value);
      const settings: PrintSettings = {
        ...(firstPage.data !== undefined && { firstPageNumber: firstPage.data }),
        ...((previous?.cellErrors !== undefined || errorDisplay !== 'displayed') && {
          cellErrors: errorDisplay,
        }),
        ...((previous?.blackAndWhite !== undefined || blackAndWhite.checked) && {
          blackAndWhite: blackAndWhite.checked,
        }),
        ...(Object.keys(text).length && { headerFooter: headerFooter.data }),
        ...((previous?.paper !== undefined || paper.value !== 'A4') && {
          paper: paper.value as PrintSettings['paper'],
        }),
        ...((previous?.orientation !== undefined || orientation.value !== 'portrait') && {
          orientation: orientation.value as PrintSettings['orientation'],
        }),
        ...((previous?.scale !== undefined || printScale !== 100) && { scale: printScale }),
        ...((previous?.pageOrder || pageOrder.value === 'downThenOver') && {
          pageOrder: pageOrder.value as PrintSettings['pageOrder'],
        }),
        ...((previous?.appearance ||
          !appearance.gridLines ||
          appearance.headings ||
          appearance.horizontalCentered ||
          appearance.verticalCentered) && { appearance }),
        ...(marginInputs.some(Boolean) && {
          margins: { ...previous?.margins, top, right, bottom, left },
        }),
        ...(repeatRows && { repeatRows }),
        ...(repeatColumns && { repeatColumns }),
        ...(afterRows && { rowBreaks: afterRows }),
        ...(afterColumns && { columnBreaks: afterColumns }),
        ...(range && { range }),
      };
      save.disabled = exportButton.disabled = true;
      status.textContent = '';
      if (persist) {
        await book.execute({
          protocolVersion: 1,
          commandId: crypto.randomUUID(),
          workbookId: book.id,
          baseRevision: revision,
          type: 'core.sheet.printSettings',
          payload: { sheetId: sheet.id, settings },
        });
        if (isOpen()) dialog.close();
        if (app.getWorkbook() === book) notice('Print settings saved.');
      } else {
        const snapshot = await book.toNativeJSON();
        check();
        const { text } = exportPrint(snapshot, {
          sheetId: sheet.id,
          range: range ?? null,
          layout: settings,
        });
        download(text);
        dialog.close();
        notice('Open the downloaded layout to print or save as PDF.');
      }
    } catch (error) {
      if (isOpen()) status.textContent = error instanceof Error ? error.message : String(error);
    } finally {
      save.disabled = book.isReadOnly;
      exportButton.disabled = false;
    }
  };
  form.addEventListener('submit', (event) => {
    event.preventDefault();
    void submit(true);
  });
  exportButton.addEventListener('click', () => void submit(false));
  modal('Print layout', form);
  area.focus();
}
