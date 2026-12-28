import {
  CalculationMode,
  UniverSheetsCorePreset
} from '@univerjs/preset-sheets-core';
import core from '@univerjs/preset-sheets-core/locales/en-US';
import { UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting';
import conditionalFormatting from '@univerjs/preset-sheets-conditional-formatting/locales/en-US';
import { UniverSheetsDataValidationPreset } from '@univerjs/preset-sheets-data-validation';
import dataValidation from '@univerjs/preset-sheets-data-validation/locales/en-US';
import { UniverSheetsDrawingPreset } from '@univerjs/preset-sheets-drawing';
import drawing from '@univerjs/preset-sheets-drawing/locales/en-US';
import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter';
import filter from '@univerjs/preset-sheets-filter/locales/en-US';
import { UniverSheetsFindReplacePreset } from '@univerjs/preset-sheets-find-replace';
import findReplace from '@univerjs/preset-sheets-find-replace/locales/en-US';
import { UniverSheetsHyperLinkPreset } from '@univerjs/preset-sheets-hyper-link';
import hyperLink from '@univerjs/preset-sheets-hyper-link/locales/en-US';
import { UniverSheetsNotePreset } from '@univerjs/preset-sheets-note';
import note from '@univerjs/preset-sheets-note/locales/en-US';
import { UniverSheetsSortPreset } from '@univerjs/preset-sheets-sort';
import sort from '@univerjs/preset-sheets-sort/locales/en-US';
import { UniverSheetsTablePreset } from '@univerjs/preset-sheets-table';
import table from '@univerjs/preset-sheets-table/locales/en-US';
import {
  createUniver,
  LocaleType,
  mergeLocales,
  type IPreset
} from '@univerjs/presets';
import '@univerjs/preset-sheets-core/lib/index.css';
import '@univerjs/preset-sheets-conditional-formatting/lib/index.css';
import '@univerjs/preset-sheets-data-validation/lib/index.css';
import '@univerjs/preset-sheets-drawing/lib/index.css';
import '@univerjs/preset-sheets-filter/lib/index.css';
import '@univerjs/preset-sheets-find-replace/lib/index.css';
import '@univerjs/preset-sheets-hyper-link/lib/index.css';
import '@univerjs/preset-sheets-note/lib/index.css';
import '@univerjs/preset-sheets-sort/lib/index.css';
import '@univerjs/preset-sheets-table/lib/index.css';
import '~/styles/editor.css';
import { NEW_TABLE_STYLE } from '~/xlsx/table-styles';
import { functionDescriptions, functionExecutors } from './custom-functions';
import { matchTableButtons } from './table-buttons';
import { editorTheme } from './theme';

/** Controls for things that aren't written to .xlsx files here. */
const HIDDEN = [
  'base-ui.operation.toggle-fullscreen',
  'base-ui.operation.toggle-shortcut-panel',
  'ui.operation.open-feature-search',
  'sheet.command.add-range-protection-from-context-menu',
  'sheet.command.add-range-protection-from-sheet-bar',
  'sheet.command.add-range-protection-from-toolbar',
  'sheet.command.change-sheet-protection-from-sheet-bar',
  'sheet.command.delete-range-protection-from-context-menu',
  'sheet.command.delete-worksheet-protection-from-sheet-bar',
  'sheet.command.set-range-protection-from-context-menu',
  'sheet.command.view-sheet-permission-from-context-menu',
  'sheet.command.view-sheet-permission-from-sheet-bar',
  'sheet.contextMenu.permission',
  'sheet.menu.worksheet-background-image',
  'sheet.command.insert-cell-image',
  'sheet.command.save-cell-images',
  'sheet.command.set-shrink-to-fit',
  'sheet.menu.quick-dropdown',
  'sheet.menu.quick-date',
  'sheets-formula-ui.operation.calculation-options',
  // Shorter ways to the same thing, left out so that sorting, filters, and
  // tables fit in the bar.
  'sheet.command.set-range-font-increase',
  'sheet.command.set-range-font-decrease',
  'sheet.command.set-text-rotation',
  'sheet.menu.zoom-ratio',
  'data-validation.command.insert-quick-rule',
  'sheet.command.add-data-bar-conditional-rule',
  'sheet.command.add-icon-set-conditional-rule',
  'formula-ui.operation.insert-function.financial',
  'formula-ui.operation.insert-function.logical',
  'formula-ui.operation.insert-function.text',
  'formula-ui.operation.insert-function.date',
  'formula-ui.operation.insert-function.lookup',
  'formula-ui.operation.insert-function.math',
  'formula-ui.operation.insert-function.statistical',
  'formula-ui.operation.insert-function.engineering',
  'formula-ui.operation.insert-function.information',
  'formula-ui.operation.insert-function.database'
];

/** Clearer words for a few of Univer's labels. */
const findWords = findReplace['find-replace'];
const clearer = {
  'find-replace': {
    ...findWords,
    toolbar: 'Find and replace',
    dialog: {
      ...findWords.dialog,
      title: 'Find and replace',
      'advanced-finding': 'Replace and more options',
      'replace-placeholder': 'Replace with',
      'replace-all': 'Replace all',
      'case-sensitive': 'Match case',
      'match-the-whole-cell': 'Match the whole cell',
      'match-the-whole-word': 'Match whole words',
      'find-direction': {
        title: 'Order',
        row: 'By row',
        column: 'By column'
      },
      'find-scope': {
        title: 'Look in',
        'current-sheet': 'This sheet',
        workbook: 'All sheets'
      },
      'find-by': { title: 'Look at', value: 'Values', formula: 'Formulas' },
      'no-match': 'No match found.',
      'no-result': 'No match'
    },
    replace: {
      ...findWords.replace,
      confirm: { title: 'Replace all matches?' }
    }
  }
};

/** Univer's own words where they'd puzzle somebody here. */
const REWORDED: [pattern: RegExp, text: string][] = [
  [/contact the creator/, 'You’re only looking at this workbook, so nothing was changed.'],
  [/^Alert$/, 'Looking only'],
  [/legal link/, 'Enter a web address, such as https://example.com'],
  [/^ok$/, 'OK']
];

function reword<T>(words: T): T {
  if (typeof words === 'string')
    return (REWORDED.find(([pattern]) => pattern.test(words))?.[1] ?? words) as T;
  if (!words || typeof words !== 'object') return words;
  if (Array.isArray(words)) return words.map(reword) as T;
  return Object.fromEntries(
    Object.entries(words).map(([key, value]) => [key, reword(value)])
  ) as T;
}

/**
 * A table's name tag covers the cells above it, so it isn't drawn. Table
 * styles are drawn by this app, so a new table starts with 1 of Excel's names
 * and no look from Univer.
 */
function withOwnTables(preset: IPreset): IPreset {
  return {
    ...preset,
    plugins: preset.plugins.map((entry) => {
      const plugin = Array.isArray(entry) ? entry[0] : entry;
      const name = (plugin as { pluginName?: string }).pluginName;
      if (name === 'SHEET_TABLE_UI_PLUGIN')
        return [plugin, { hideAnchor: true }] as typeof entry;
      if (name === 'SHEET_TABLE_PLUGIN')
        return [
          plugin,
          { userThemes: [{ name: NEW_TABLE_STYLE, style: {} }], defaultThemeIndex: 0 }
        ] as typeof entry;
      return entry;
    })
  };
}

export type Univer = ReturnType<typeof mountUniver>;
export type UniverApi = Univer['univerAPI'];

/**
 * Starts the grid. This file and everything it imports load only in the
 * browser, on the editor page.
 */
export function mountUniver(
  container: HTMLElement,
  options: {
    dark: boolean;
    compact: boolean;
    /** Calculates formulas away from the page */
    worker: Worker;
  }
) {
  matchTableButtons();
  return createUniver({
    darkMode: options.dark,
    theme: editorTheme(options.dark),
    locale: LocaleType.EN_US,
    locales: {
      [LocaleType.EN_US]: reword(
        mergeLocales(
          core,
          conditionalFormatting,
          dataValidation,
          drawing,
          filter,
          clearer,
          hyperLink,
          note,
          sort,
          table
        )
      )
    },
    presets: [
      UniverSheetsCorePreset({
        container,
        header: true,
        toolbar: !options.compact,
        ribbonType: 'simple',
        formulaBar: true,
        contextMenu: true,
        menu: Object.fromEntries(HIDDEN.map((id) => [id, { hidden: true }])),
        footer: {
          sheetBar: true,
          statisticBar: !options.compact,
          menus: !options.compact,
          zoomSlider: !options.compact
        },
        workerURL: options.worker,
        // Excel's saved values stay until something they depend on changes.
        formula: {
          initialFormulaComputing: CalculationMode.NO_CALCULATION,
          function: functionExecutors,
          description: functionDescriptions
        }
      }),
      UniverSheetsConditionalFormattingPreset(),
      UniverSheetsDataValidationPreset(),
      UniverSheetsDrawingPreset(),
      UniverSheetsFilterPreset(),
      UniverSheetsFindReplacePreset(),
      UniverSheetsHyperLinkPreset(),
      UniverSheetsNotePreset(),
      UniverSheetsSortPreset(),
      withOwnTables(UniverSheetsTablePreset())
    ]
  });
}
