import { createFileRoute, Link } from '@tanstack/react-router';
import { useTheme } from 'next-themes';
import type { ReactNode } from 'react';
import { InThisBrowser } from '~/components/home/here';
import { OwnFunction } from '~/components/home/own-function';
import { Entry, PaperPattern } from '~/components/home/paper';
import { SameFile } from '~/components/home/same-file';
import { shown, useNear, useSample } from '~/components/home/sample';
import { StampDemo } from '~/components/home/stamp-demo';
import { ChartDrawing } from '~/components/chart-drawing';
import { Logo } from '~/components/logo';
import { PoweredBy } from '~/components/powered-by';
import { Button } from '~/components/ui/button';
import { ReceiptLines } from '~/editor/receipt';
import { useNewWorkbook } from '~/files/new-workbook';
import { useFilePicker, useOpening } from '~/files/opening';
import { useSession } from '~/lib/auth-client';
import { site, siteUrl } from '~/lib/site';
import { config } from '~/quadrille.config';
import { samples } from '~/samples';
import { seo } from '~/utils/seo';

export const Route = createFileRoute('/')({
  head: () =>
    seo({
      title: `${config.name}: edit Excel files online and get them back intact`,
      description: site.description,
      path: '/',
      jsonLd: {
        '@context': 'https://schema.org',
        '@type': 'WebApplication',
        name: config.name,
        url: siteUrl('/'),
        description: site.description,
        applicationCategory: 'BusinessApplication',
        operatingSystem: 'Any',
        browserRequirements: 'Needs a current browser with JavaScript',
        featureList: [
          'Open, edit, and download .xlsx files',
          'Keep charts, pivot tables, and print settings in the file',
          'Approval stamps on ranges',
          'Shared workspaces with versions'
        ]
      }
    }),
  component: Home
});

function Home() {
  return (
    <div className='overflow-x-clip'>
      <Top />
      <main className='ledger [--gutter:26px] md:[--gutter:206px]'>
        <span
          data-margin
          aria-hidden
          className='absolute top-0 left-[calc(var(--gutter)-1px)]'
        />
        <Front />
        <div className='pl-(--gutter)'>
          <Entry
            id='stays'
            title='What stays in the file'
            about={
              <p>
                Most online editors take your file apart and build a new one.{' '}
                {config.name} keeps the file you opened and writes your changes
                into it. Every part you didn’t touch stays exactly as it was:
                charts, pivot tables, themes, print settings.
              </p>
            }
          >
            <SameFile />
          </Entry>
          <Entry
            id='receipt'
            title='The receipt'
            about={
              <p>
                After a file opens, a slip on the side says what came in, what
                is kept but can’t be edited here, and which formulas give
                another result here than Excel saved. This is the receipt for{' '}
                {shown.file}. Pick a line to open it.
              </p>
            }
          >
            <HomeReceipt />
          </Entry>
          {config.features.stamps ? (
            <Entry
              id='stamps'
              title='Stamps'
              about={
                <p>
                  Ask somebody to approve a range. Their stamp has a name and a
                  date, and it locks the range. When anything the range depends
                  on changes later, the stamp says so.
                </p>
              }
            >
              <StampDemo />
            </Entry>
          ) : null}
          <Entry
            id='own'
            title='Make it your own'
            about={
              <>
                <p>
                  Whoever owns this app can change how it works, by asking for
                  it in plain words: “Add a function that counts the workdays
                  left before a show.” Each function is 1 short file, and the
                  formula bar suggests it as you type.
                </p>
              </>
            }
          >
            <OwnFunction />
            <p className='mt-4 max-w-[62ch] text-sm text-pretty text-soft'>
              The name, colors, limits, and which parts are on are in 1 file
              too, src/quadrille.config.ts.
            </p>
          </Entry>
          <Entry
            id='table'
            title='What works, and what doesn’t'
            about={
              <p>
                An honest list, so you know before you open something important.
              </p>
            }
          >
            <Works />
          </Entry>
          <Entry id='questions' title='Questions' about={null}>
            <Questions />
          </Entry>
        </div>
      </main>
      <Bottom />
    </div>
  );
}

function Top() {
  const { data, isPending } = useSession();
  return (
    <header className='sticky top-0 z-20 flex h-11 items-center border-b border-line-strong bg-paper pr-2 md:pr-6'>
      <Link
        to='/'
        className='flex h-full items-center gap-2.5 pr-3 pl-3 font-heading text-[19px] focus-visible:outline-offset-[-2px]'
      >
        <Logo className='size-6' />
        {config.name}
      </Link>
      <span className='flex-1' />
      {config.features.accounts && !isPending ? (
        data ? (
          <Button asChild size='sm'>
            <Link to='/dashboard'>Your workbooks</Link>
          </Button>
        ) : (
          <>
            <Button asChild variant='ghost' size='sm'>
              <Link to='/sign-in'>Sign in</Link>
            </Button>
            <Button asChild variant='outline' size='sm' className='ml-1.5'>
              <Link to='/sign-up'>Create an account</Link>
            </Button>
          </>
        )
      ) : null}
    </header>
  );
}

function Front() {
  const pick = useFilePicker();
  const create = useNewWorkbook();
  const { openSample } = useOpening();
  return (
    <section className='relative pl-(--gutter)'>
      <PaperPattern className='absolute inset-0 h-full w-full' />
      <div className='relative px-4 pt-7 pb-14 md:pt-[68px] md:pr-8 md:pb-[100px] md:pl-10'>
        <h1 className='max-w-[1080px] font-heading text-[38px] leading-10 tracking-[-0.01em] text-balance md:text-[60px] md:leading-[60px] lg:text-[78px] lg:leading-[80px]'>
          Open an Excel file, change it, and get the same file back.
        </h1>
        <p className='mt-5 w-fit max-w-[600px] bg-paper text-[17px] leading-[26px] text-pretty md:-ml-px md:pr-3 md:text-lg md:leading-[30px]'>
          {config.name} is an online spreadsheet for real .xlsx files. Only your
          changes are written, and no account is needed.
        </p>

        <div className='mt-6 grid items-start gap-x-20 gap-y-10 md:mt-10 md:gap-y-[60px] xl:grid-cols-[minmax(0,600px)_minmax(0,460px)]'>
        <div className='relative w-full max-w-[640px] border-2 border-pen bg-paper px-4 py-5 md:px-[38px] md:py-[38px]'>
          <div className='flex flex-wrap gap-2.5'>
            <Button size='lg' onClick={pick}>
              Open a file
            </Button>
            <Button size='lg' variant='outline' onClick={create}>
              New workbook
            </Button>
          </div>
          <p className='mt-4 text-sm text-pretty'>
            <span className='max-md:hidden'>
              Or drop an .xlsx or .csv file anywhere on this page.{' '}
            </span>
            Files stay on your device.
          </p>
          <span
            aria-hidden
            className='absolute -right-[5px] -bottom-[5px] size-2.5 border-2 border-paper bg-pen'
          />
        </div>

          <div className='max-w-[640px] empty:hidden xl:row-start-2'>
            <InThisBrowser />
          </div>
          {config.features.samples ? (
            <div className='relative max-w-[640px] xl:row-span-2'>
              <h2 className='border border-b-0 border-line-strong bg-desk px-3 py-2 text-[13px] font-medium'>
                Samples
              </h2>
              <ul className='border border-line-strong bg-paper text-sm'>
                {samples.map((sample) => (
                  <li key={sample.id} className='border-b last:border-b-0'>
                    <button
                      type='button'
                      onClick={() => openSample(sample.id)}
                      className='grid min-h-10 w-full cursor-pointer items-center px-3 py-2 text-left hover:bg-wash focus-visible:outline-offset-[-2px] sm:grid-cols-[8.5rem_1fr]'
                    >
                      <span className='font-medium'>{sample.name}</span>
                      <span className='text-soft'>{sample.about}</span>
                    </button>
                  </li>
                ))}
              </ul>
              <p className='mt-2.5 w-fit bg-paper text-[13px] text-pretty text-soft'>
                From Ferris &amp; Dole, a made-up shop in Dayton, Ohio, that
                repairs and rents stage lighting.
              </p>
            </div>
          ) : null}
        </div>
      </div>
    </section>
  );
}

function HomeReceipt() {
  const [ref, near] = useNear<HTMLDivElement>();
  const { data, isError } = useSample(near);
  const { openSample } = useOpening();
  return (
    <div
      ref={ref}
      className='grid items-start gap-x-10 gap-y-8 lg:grid-cols-[340px_minmax(0,1fr)]'
    >
      <div className='min-h-[420px] border border-line-strong bg-popover text-[13px]'>
      <h3 className='flex h-11 items-center border-b px-4 font-heading text-lg'>
        Receipt
      </h3>
      {data ? (
        <ReceiptLines
          fileName={shown.file}
          report={data.opened.report}
          differences={[]}
          checked
          onGo={() => openSample(shown.id)}
        />
      ) : (
        <p role='status' className='px-4 py-3 text-soft'>
          {isError
            ? 'The sample didn’t load. Reload the page to try again.'
            : `Reading ${shown.file}`}
        </p>
      )}
      </div>
      {data?.opened.report.charts[0] ? (
        <figure>
          <div className='h-[320px]'>
            <ChartDrawing
              chart={data.opened.report.charts[0]}
              series={data.opened.report.charts[0].series}
            />
          </div>
          <figcaption className='mt-3 max-w-[52ch] text-[13px] text-pretty text-soft'>
            A chart is drawn from its own data and locked in its place. The
            chart itself stays in the file for Excel.
          </figcaption>
        </figure>
      ) : null}
    </div>
  );
}

type Row = [what: string, here: string, file: string];
const EDITED: Row[] = [
  ['Values and formulas', 'Edit', 'Your changes'],
  ['Fonts, fills, borders, number formats', 'Edit', 'Your changes'],
  ['Rows, columns, merged cells, frozen panes', 'Edit', 'Your changes, with every reference updated'],
  ['Sheets', 'Add, rename, move, delete', 'Your changes'],
  ['Tables, sorting, filters', 'Edit', 'Your changes'],
  ['Conditional formats, validation lists', 'Edit', 'Your changes'],
  ['Notes, links, images', 'Edit', 'Your changes']
];
const KEPT: Row[] = [
  ['Charts', 'Shown as a locked picture', 'Kept as they were'],
  ['Pivot tables', 'Shown as their cells', 'Kept, and not refreshed'],
  ['Shapes, sparklines, comment threads', 'Listed on the receipt', 'Kept as they were'],
  ['Themes, print settings, custom XML', 'Not shown', 'Kept as they were']
];
const megabytes = Math.round(config.limits.maxFileBytes / 1_000_000);
const NOT: Row[] = [
  ['Macros (.xlsm)', 'Not opened', 'Save a copy as .xlsx first'],
  ['Old .xls files, files with a password', 'Not opened', 'Save a copy as .xlsx first'],
  [
    `Over ${megabytes} MB or ${config.limits.maxCells.toLocaleString('en-US')} filled cells`,
    'Not opened',
    'Split the file first'
  ],
  ['2 people typing at once', '1 person has the pen', 'Others see each save within seconds']
];

function Works() {
  return (
    <table className='w-full border border-line-strong bg-paper text-left text-sm max-sm:block'>
      <thead className='max-sm:sr-only'>
        <tr className='h-9 border-b border-line-strong bg-desk text-[13px]'>
          <th className='w-[42%] border-r-[1.5px] border-r-margin px-3 font-medium'>
            In the file
          </th>
          <th className='w-[25%] px-3 font-medium'>Here</th>
          <th className='px-3 font-medium'>In your download</th>
        </tr>
      </thead>
      <Group title='Edited here' rows={EDITED} />
      <Group title='Kept, not editable' rows={KEPT} />
      <Group title='Not supported' rows={NOT} />
    </table>
  );
}

function Group({ title, rows }: { title: string; rows: Row[] }) {
  return (
    <tbody className='max-sm:block'>
      <tr className='border-b border-line-strong max-sm:block'>
        <th
          colSpan={3}
          scope='colgroup'
          className='px-3 pt-4 pb-1.5 font-heading text-lg font-medium max-sm:block'
        >
          {title}
        </th>
      </tr>
      {rows.map(([what, here, file]) => (
        <tr
          key={what}
          className='border-b last:border-b-line-strong max-sm:block max-sm:px-3 max-sm:py-2'
        >
          <th
            scope='row'
            className='font-normal max-sm:block max-sm:font-medium sm:border-r-[1.5px] sm:border-r-margin sm:px-3 sm:py-2'
          >
            {what}
          </th>
          <td className='text-soft max-sm:inline sm:px-3 sm:py-2'>
            {here}
            <span className='sm:hidden'>. </span>
          </td>
          <td className='text-soft max-sm:inline sm:px-3 sm:py-2'>{file}</td>
        </tr>
      ))}
    </tbody>
  );
}

const QUESTIONS: [string, ReactNode][] = [
  [
    'Is my file uploaded?',
    `Not without an account. The file is read, changed, and written on your computer, and kept in this browser until you remove it. With an account, a workbook is uploaded when you choose it or make it in a workspace, and only members and people with a link you made can see it.`
  ],
  [
    'Will it still look right in Excel?',
    'Yes. The parts you didn’t change are the same bytes Excel wrote, and changed cells keep their styles. Excel calculates everything again when it opens the file. Before each download you get a list of your changes, and you can put any line back.'
  ],
  [
    `Is ${config.name} an alternative to Google Sheets?`,
    `For people and small teams who work with Excel files and want a spreadsheet they can change, yes. Workspaces have folders, versions, approvals, and links for looking. 1 person edits a workbook at a time, so if several people need to type in the same sheet at once, Google Sheets is the better choice.`
  ],
  [
    'Which formulas work?',
    'Nearly all the common ones, and most of Excel’s list. When a file opens, every formula is calculated again and compared with what Excel saved. A few unusual ones give another result, and they keep Excel’s value and go on the receipt.'
  ],
  [
    'Can I use it on a phone?',
    'For reading and small changes, yes: tap a cell, tap again to edit it, and find the rest at the bottom of the screen. For more than that, use a computer.'
  ]
];

function Questions() {
  return (
    <dl className='max-w-[62ch] md:-mt-8 md:max-w-[62ch]'>
      {QUESTIONS.map(([question, answer]) => (
        <div key={question} className='border-b py-5 first:pt-0 last:border-b-0'>
          <dt className='font-heading text-xl'>{question}</dt>
          <dd className='mt-1.5 text-[15px] leading-6 text-pretty'>{answer}</dd>
        </div>
      ))}
    </dl>
  );
}

function Bottom() {
  const { resolvedTheme, setTheme } = useTheme();
  const pick = useFilePicker();
  return (
    <footer className='ledger border-t [--gutter:26px] md:[--gutter:206px] border-line-strong bg-desk'>
      <div className='flex flex-wrap items-center gap-x-6 gap-y-4 py-8 pr-4 pl-[calc(var(--gutter)+1rem)] text-sm md:pr-8 md:pl-[calc(var(--gutter)+2.5rem)]'>
        <PoweredBy />
        <span className='flex-1 max-md:hidden' />
        <Button variant='link' size='sm' onClick={pick}>
          Open a file
        </Button>
        {config.features.accounts ? (
          <Button asChild variant='link' size='sm'>
            <Link to='/sign-in'>Sign in</Link>
          </Button>
        ) : null}
        {config.features.darkTheme ? (
          <Button
            variant='link'
            size='sm'
            onClick={() => setTheme(resolvedTheme === 'dark' ? 'light' : 'dark')}
          >
            Switch between light and dark paper
          </Button>
        ) : null}
      </div>
    </footer>
  );
}
