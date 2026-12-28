import { useState } from 'react';
import { Button } from '~/components/ui/button';
import { Input } from '~/components/ui/field';
import { fileSize } from '~/lib/format';
import { cellName } from '~/xlsx/refs';
import type { OpenedFile, Sheet } from '~/xlsx/types';
import parts from '~/samples/parts.json';
import { shown, useNear, useSample } from './sample';

type Part = { name: string; size: number; same?: boolean };

/** What the file is made of; the parts that 1 changed cell writes come first. */
const rank = ({ name }: Part) =>
  name.endsWith('/sheet1.xml') ? 0 : name === 'xl/workbook.xml' ? 1 : 2;
const inOrder = (list: Part[]) => list.sort((a, b) => rank(a) - rank(b));
const untouched: Part[] = inOrder(
  (parts as Record<string, Part[]>)[shown.id]!.map((part) => ({ ...part }))
);

/** The first number somebody typed on the first sheet */
function firstNumber(opened: OpenedFile) {
  const id = opened.snapshot.sheetOrder[0]!;
  const sheet = opened.snapshot.sheets[id] as Sheet;
  let best: { row: number; column: number; value: number } | null = null;
  for (const [r, row] of Object.entries(sheet.cellData))
    for (const [c, cell] of Object.entries(row)) {
      const label = sheet.cellData[Number(r)]?.[0]?.v;
      if (typeof cell?.v !== 'number' || cell.f || cell.si || !label) continue;
      if (!best || Number(r) < best.row)
        best = { row: Number(r), column: Number(c), value: cell.v };
    }
  return best && { ...best, sheetId: id, sheet };
}

/** Changes 1 cell of a real file, writes it, and compares every part. */
export function SameFile() {
  const [ref, near] = useNear<HTMLDivElement>();
  const sample = useSample(near);
  const [typed, setTyped] = useState('');
  const [written, setWritten] = useState<Part[] | null>(null);
  const [bytes, setBytes] = useState<Uint8Array | null>(null);
  const [busy, setBusy] = useState(false);
  const [failed, setFailed] = useState(false);
  const cell = sample.data ? firstNumber(sample.data.opened) : null;
  const at = cell ? cellName(cell.row, cell.column) : '';

  const write = async () => {
    if (!sample.data || !cell) return;
    setBusy(true);
    setFailed(false);
    try {
      const [{ buildFile }, { Zip }, { functionNames }] = await Promise.all([
        import('~/files/client'),
        import('~/xlsx/zip'),
        import('~/functions')
      ]);
      const snapshot = structuredClone(sample.data.opened.snapshot);
      const target = snapshot.sheets[cell.sheetId]!.cellData[cell.row]![cell.column]!;
      target.v = Number(typed.replace(/[$,\s]/g, '') || cell.value + 100);
      const made = await buildFile({
        original: sample.data.bytes,
        snapshot,
        ops: [],
        customFunctions: functionNames
      });
      const before = Zip.open(sample.data.bytes);
      const after = Zip.open(made.bytes);
      setBytes(made.bytes);
      setWritten(
        inOrder(
          after.names().map((name) => {
            const now = after.bytes(name);
            const then = before.has(name) ? before.bytes(name) : null;
            return {
              name,
              size: now.length,
              same:
                then?.length === now.length && then.every((b, i) => b === now[i])
            };
          })
        )
      );
    } catch (error) {
      console.error(error);
      setFailed(true);
    }
    setBusy(false);
  };
  const same = written?.filter((p) => p.same).length ?? 0;

  return (
    <div ref={ref} className='border border-line-strong bg-paper'>
      <form
        className='flex flex-wrap items-end gap-3 border-b border-line-strong bg-desk px-4 py-4'
        onSubmit={(event) => {
          event.preventDefault();
          void write();
        }}
      >
        <div>
          <label htmlFor='home-cell' className='block text-[13px] text-soft'>
            {cell ? (
              <>
                {shown.file}, cell {at}: {cell.value.toLocaleString('en-US')}
              </>
            ) : (
              shown.file
            )}
          </label>
          <Input
            id='home-cell'
            inputMode='decimal'
            pattern='[$]?[0-9,. ]*'
            title='A number, such as 21500'
            className='mt-1.5 w-44'
            placeholder={cell ? `Such as ${cell.value + 100}` : ''}
            value={typed}
            onChange={(event) => setTyped(event.target.value)}
          />
        </div>
        <Button type='submit' disabled={!cell || busy}>
          Change it and write the file
        </Button>
        {bytes ? (
          <Button
            variant='outline'
            onClick={async () => {
              const { saveAs, XLSX_TYPE } = await import('~/files/client');
              saveAs(bytes, shown.file, XLSX_TYPE);
            }}
          >
            Download it
          </Button>
        ) : null}
      </form>
      <div className='text-[13px]'>
        <p role='status' className='border-b px-4 py-2.5 font-medium'>
          {failed || sample.isError
            ? 'The file couldn’t be written. Reload the page to try again.'
            : written
              ? `${same} of ${written.length} parts are the same, byte for byte. ${written.length - same} changed.`
              : `An .xlsx file is a package of parts. This one has ${untouched.length}.`}
        </p>
        <table className='w-full table-fixed text-left'>
          <caption className='sr-only'>
            {written ? 'Parts of the file that was written' : 'Parts of the file'}
          </caption>
          <colgroup>
            <col className='w-24 sm:w-28' />
            <col />
            <col className='w-28 max-sm:hidden' />
          </colgroup>
          <tbody>
            {(written ?? untouched).map((part) => (
              <tr key={part.name} className='h-7 border-b last:border-b-0'>
                <td
                  className={`border-r-[1.5px] border-r-margin px-4 ${part.same === false ? 'bg-wash font-semibold text-pen' : 'text-soft'}`}
                >
                  {part.same === undefined
                    ? 'Original'
                    : part.same
                      ? 'Same'
                      : 'Changed'}
                </td>
                <td
                  className={`truncate px-3 ${part.same === false ? 'bg-wash font-semibold' : ''}`}
                  title={part.name}
                >
                  {part.name}
                </td>
                <td
                  className={`px-4 text-right whitespace-nowrap text-soft max-sm:hidden ${part.same === false ? 'bg-wash' : ''}`}
                >
                  {fileSize(part.size)}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}
