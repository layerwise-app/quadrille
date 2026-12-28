import { UniverSheetsCoreWorkerPreset } from '@univerjs/preset-sheets-core/worker';
import {
  createUniver,
  ICommandService,
  LocaleType,
  UniverInstanceType,
  type IWorkbookData
} from '@univerjs/presets';
import { facts, functionExecutors } from '~/editor/custom-functions';
import type { Snapshot } from '~/xlsx/types';

const START = 'formula.mutation.set-formula-calculation-start';
const NOTICE = 'formula.mutation.set-formula-calculation-notification';

/** Works out every formula with the editor's own engine, without a browser. */
export async function calculate(
  snapshot: Snapshot,
  isStamped: typeof facts.isStamped = () => false
): Promise<Snapshot> {
  facts.isStamped = isStamped;
  const { univer } = createUniver({
    locale: LocaleType.EN_US,
    presets: [
      UniverSheetsCoreWorkerPreset({ formula: { function: functionExecutors } })
    ]
  });
  const commands = univer.__getInjector().get(ICommandService);
  const workbook = univer.createUnit(
    UniverInstanceType.UNIVER_SHEET,
    structuredClone(snapshot) as unknown as IWorkbookData
  ) as unknown as { save(): Snapshot };
  await new Promise<void>((resolve, reject) => {
    const late = setTimeout(
      () => reject(new Error('The formulas took too long.')),
      30_000
    );
    commands.onCommandExecuted((command) => {
      const state = (command.params as { functionsExecutedState?: number })
        ?.functionsExecutedState;
      if (command.id !== NOTICE || state !== 3) return;
      clearTimeout(late);
      // The results are written in the same turn.
      setTimeout(resolve, 0);
    });
    void commands.executeCommand(
      START,
      { commands: [], forceCalculation: true },
      { onlyLocal: true }
    );
  });
  const result = structuredClone(workbook.save());
  // Only results are taken, so the rest stays as it was written by hand.
  const out = structuredClone(snapshot);
  for (const sheet of Object.values(out.sheets))
    for (const [r, row] of Object.entries(sheet.cellData))
      for (const [c, cell] of Object.entries(row)) {
        const from = result.sheets[sheet.id]?.cellData[Number(r)]?.[Number(c)];
        if (cell?.f && from) Object.assign(cell, { v: from.v, t: from.t });
      }
  return out;
}
