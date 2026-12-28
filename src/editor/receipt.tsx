import type { ReactNode } from 'react';
import { count } from '~/lib/format';
import { cellName, rangeName } from '~/xlsx/refs';
import type { FileReport, Place } from '~/xlsx/types';
import type { Difference } from '~/workbook/doc';
import { Panel } from './panel';

type Go = (place: Place) => void;

function Line({
  label,
  value,
  place,
  onGo
}: {
  label: string;
  value: number | string;
  place?: Place;
  onGo: Go;
}) {
  const inside = (
    <>
      <span className='min-w-0 truncate'>{label}</span>
      <span className='leader' />
      <span>{typeof value === 'number' ? value.toLocaleString('en-US') : value}</span>
    </>
  );
  const look = 'flex min-h-7 w-full items-baseline gap-1.5 px-4 py-1 text-left';
  return place ? (
    <button
      type='button'
      onClick={() => onGo(place)}
      className={`${look} cursor-pointer hover:bg-wash focus-visible:outline-offset-[-2px]`}
    >
      {inside}
    </button>
  ) : (
    <p className={look}>{inside}</p>
  );
}

function Part({ title, children }: { title: string; children: ReactNode }) {
  return (
    <section className='border-b py-3 last:border-b-0'>
      <h3 className='px-4 pb-1 font-semibold'>{title}</h3>
      {children}
    </section>
  );
}

/** What came in with a file, line by line. */
export function Receipt({
  onClose,
  ...lines
}: ReceiptProps & { onClose: () => void }) {
  return (
    <Panel title='Receipt' onClose={onClose}>
      <ReceiptLines {...lines} />
    </Panel>
  );
}

type ReceiptProps = {
  fileName: string | null;
  report: FileReport;
  differences: Difference[];
  checked: boolean;
  onGo: Go;
};

export function ReceiptLines({
  fileName,
  report,
  differences,
  checked,
  onGo
}: ReceiptProps) {
  const formulas = report.sheets.reduce((n, s) => n + s.formulas, 0);
  const sheetName = (id: string) =>
    report.sheets.find((s) => s.id === id)?.name ?? '';
  const start = (id: string): Place => ({ sheetId: id, row: 0, column: 0 });
  const lines: [string, number, Place | undefined][] = [
    ['Formulas', formulas, report.firstFormula],
    ['Tables', report.tables.length, report.tables[0]?.place],
    ['Named ranges', report.names.length, report.names.find((n) => n.place)?.place],
    ['Notes', report.notes.length, report.notes[0]?.place],
    ['Links', report.links.length, report.links[0]?.place],
    ['Images', report.images.length, report.images[0]?.place],
    [
      'Conditional formats',
      report.conditionalFormats.length,
      report.conditionalFormats[0]?.place
    ],
    ['Validation rules', report.validations.length, report.validations[0]?.place]
  ];
  const kept =
    report.charts.length + report.pivots.length + report.kept.length > 0;
  return (
    <>
      <p className='border-b px-4 py-3 text-soft'>
        What came in with{' '}
        <span className='font-medium break-words text-ink'>
          {fileName ?? 'this file'}
        </span>
        . Pick a line to go there.
      </p>
      <Part title={count(report.sheets.length, 'sheet')}>
        {report.sheets.map((sheet) => (
          <Line
            key={sheet.id}
            label={`${sheet.name}${sheet.hidden ? ' (hidden)' : ''}`}
            value={count(sheet.cells, 'cell')}
            place={sheet.hidden ? undefined : start(sheet.id)}
            onGo={onGo}
          />
        ))}
      </Part>
      <Part title='Ready to edit'>
        {lines
          .filter(([, n]) => n > 0)
          .map(([label, n, place]) => (
            <Line key={label} label={label} value={n} place={place} onGo={onGo} />
          ))}
        {lines.every(([, n]) => n === 0) ? (
          <p className='px-4 text-soft'>Plain cells only.</p>
        ) : null}
      </Part>
      {kept ? (
        <Part title='Kept in the file, not editable here'>
          {report.charts.map((chart) => (
            <Line
              key={chart.id}
              label={`Chart: ${chart.title || 'no title'}`}
              value={cellName(chart.from.row, chart.from.column)}
              place={{
                sheetId: chart.sheetId,
                row: chart.from.row,
                column: chart.from.column
              }}
              onGo={onGo}
            />
          ))}
          {report.pivots.map((pivot) => (
            <Line
              key={`${pivot.sheetId}${pivot.name}`}
              label={`Pivot table: ${pivot.name}`}
              value={rangeName(pivot.range)}
              place={{
                sheetId: pivot.sheetId,
                row: pivot.range.startRow,
                column: pivot.range.startColumn
              }}
              onGo={onGo}
            />
          ))}
          {report.kept.map((item, i) => (
            <Line
              key={i}
              label={item.label}
              value={item.count}
              place={item.place}
              onGo={onGo}
            />
          ))}
        </Part>
      ) : null}
      {formulas > 0 ? (
        <Part title='Results compared with Excel'>
          {!checked ? (
            <p role='status' className='px-4 text-soft'>
              Calculating {count(formulas, 'formula')} in the background.
            </p>
          ) : differences.length === 0 ? (
            <p className='px-4 text-soft'>
              Every formula gives the result Excel saved.
            </p>
          ) : (
            <>
              <p className='px-4 pb-1 text-pretty text-soft'>
                {count(differences.length, 'formula gives', 'formulas give')}{' '}
                another result here. The sheet keeps Excel’s until you edit
                something {differences.length === 1 ? 'it depends' : 'they depend'}{' '}
                on.
              </p>
              {differences.slice(0, 200).map((d) => (
                <button
                  key={`${d.sheetId}:${d.row}:${d.column}`}
                  type='button'
                  onClick={() => onGo(d)}
                  className='block w-full cursor-pointer px-4 py-1.5 text-left hover:bg-wash focus-visible:outline-offset-[-2px]'
                >
                  <span className='block truncate'>
                    {sheetName(d.sheetId)} {cellName(d.row, d.column)}
                    <span className='text-soft'> {d.formula}</span>
                  </span>
                  <span className='flex gap-3 text-soft'>
                    <span className='truncate'>
                      Excel <span className='text-ink'>{d.saved || '(empty)'}</span>
                    </span>
                    <span className='truncate'>
                      Here <span className='text-ink'>{d.here}</span>
                    </span>
                  </span>
                </button>
              ))}
              {differences.length > 200 ? (
                <p className='px-4 pt-1 text-soft'>
                  And {(differences.length - 200).toLocaleString('en-US')} more.
                </p>
              ) : null}
            </>
          )}
        </Part>
      ) : null}
    </>
  );
}
