import { UniverSheetsCoreWorkerPreset } from '@univerjs/preset-sheets-core/worker';
import { createUniver, LocaleType } from '@univerjs/presets';
import { contains, type Range } from '~/xlsx/refs';
import { facts, functionExecutors } from './custom-functions';

/** Formulas are calculated here, so typing and scrolling never wait. */
createUniver({
  locale: LocaleType.EN_US,
  presets: [
    UniverSheetsCoreWorkerPreset({ formula: { function: functionExecutors } })
  ]
});

export type StampFacts = {
  quadrille: 'stamps';
  valid: { sheetId: string; range: Range }[];
};

let valid: StampFacts['valid'] = [];
facts.isStamped = (sheetId, range) =>
  valid.some((s) => s.sheetId === sheetId && contains(s.range, range));

addEventListener('message', ({ data }: MessageEvent<StampFacts>) => {
  if (data?.quadrille === 'stamps') valid = data.valid;
});
