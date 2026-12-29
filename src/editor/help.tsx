import { config } from '~/quadrille.config';
import { Panel } from './panel';

const megabytes = Math.round(config.limits.maxFileBytes / 1_000_000);
const cells = config.limits.maxCells.toLocaleString('en-US');

const FACTS: [string, string][] = [
  [
    'What you can edit',
    'Values, formulas, styles, rows, columns, sheets, tables, filters, conditional formats, validation lists, notes, links, and images.'
  ],
  [
    'What’s kept',
    'Everything you don’t change stays in the file as it was. Charts, pivot tables, shapes, sparklines, comments, themes, and print settings can’t be edited here, and they stay in the file too. Charts are shown as pictures.'
  ],
  [
    'What isn’t supported',
    `Macros (.xlsm), old .xls files, files with a password, and files over ${megabytes} MB or ${cells} filled cells. 2 people can’t type in the same workbook at the same moment.`
  ],
  [
    'Whether files are uploaded',
    `Not without an account. A file is read, changed, and written on this device, and kept in this browser until you remove it in the Files menu.${
      config.features.accounts
        ? ' With an account, the workbooks in your workspace are uploaded, and only its members and people with a link you made can see them.'
        : ''
    }`
  ]
];

/** What people need to know about their files, and nothing more. */
export function Help({ onClose }: { onClose: () => void }) {
  return (
    <Panel title='Help' onClose={onClose}>
      <dl className='pb-4'>
        {FACTS.map(([title, text]) => (
          <div key={title} className='border-b px-4 py-3 last:border-b-0'>
            <dt className='font-semibold'>{title}</dt>
            <dd className='mt-1 leading-5 text-pretty'>{text}</dd>
          </div>
        ))}
      </dl>
    </Panel>
  );
}
