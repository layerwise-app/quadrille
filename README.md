<a href="https://layerwise.app"><img src="https://layerwise.app/powered-by.png" alt="Powered by Layerwise" width="174" height="28" /></a>

# Quadrille

<img src="public/logo.svg" alt="" width="64" height="64" />

An online spreadsheet that opens a real .xlsx file, lets you edit it, and gives it back with only your changes in it. Opening the site opens a sheet: people type at once, or open a file. It works without an account, and then the file never leaves the browser. With an account, workbooks are saved, organized, and shared with a team. The whole app is yours to change.

## What it does

- **Opens .xlsx and .csv** in a worker, up to 15 MB and 300,000 cells. A receipt lists what came in, what is kept but can't be edited, and which formulas give another result than Excel saved.
- **Writes changes into the original file.** Charts, pivot tables, themes, print settings, and parts the app doesn't know stay byte for byte. Before a download, each change is listed and can be put back.
- **Keeps to Excel's rules.** What Excel would repair, such as merged cells in a table or a sheet name with `/`, is stopped with a message, and the writer checks again.
- **Stamps.** A range can need approval. A stamp locks it, and a later change to anything it depends on marks the stamp as out of date.
- **Workspaces** with Owners, Editors, and Viewers, folders, versions, and links that only allow looking. 1 person edits a workbook at a time and can hand over the pen.

Not included: macros, a chart editor, a pivot table editor, and editing by 2 people at the same moment.

## Run it

```bash
pnpm install
pnpm run db:migrate   # the local database
pnpm dev
```

| Command | What it does |
| --- | --- |
| `pnpm run check-types` | Checks the types |
| `pnpm run lint` | Runs oxlint |
| `pnpm test` | Runs the tests |
| `pnpm run build` | Builds for production |
| `pnpm run samples` | Writes the 4 sample workbooks again |
| `pnpm run db:generate --name <change>` | Makes a migration after you edit `src/db/schema.ts` |

## Make it yours

### Change the name, colors, limits, or parts

Everything is in [`src/quadrille.config.ts`](src/quadrille.config.ts): the name, the colors of the grid, fonts, file limits, how long the pen is held, how many versions are kept, and which parts are on. Turn off `accounts`, `shareLinks`, `stamps`, `samples`, or `darkTheme`, and its buttons and pages go away.

Colors and fonts of the pages are CSS variables in [`src/styles/design-system.css`](src/styles/design-system.css). The grid is drawn on a canvas, which can't read them, so keep its colors in the config the same.

### Replace a sample workbook

1. Put your .xlsx file in `public/samples`.
2. In [`src/samples/index.ts`](src/samples/index.ts), change `file`, `name`, and `about` on the line you want to replace. Leave the `id`.

The start hint in an empty workbook and the Files menu follow. If `samples` is off in the config, both leave them out.

The 4 that come with the app are written by `scripts/samples`. `pnpm run samples` writes all 4 again under the names in `src/samples/index.ts`, so don't run it after you replace 1.

### Add a function

1. Copy [`src/functions/tierprice.ts`](src/functions/tierprice.ts) to a new file in the same folder. Give it a `name` in capital letters, a `description`, its `arguments`, and a `run` function.
2. Add it to the list in [`src/functions/index.ts`](src/functions/index.ts).
3. Add a test to [`tests/functions.test.ts`](tests/functions.test.ts) and run `pnpm test`.

The formula bar then suggests it as you type, with its description and arguments. Excel doesn't have your function, so a downloaded file gets its last value, and the list of changes says so.

## Where things are

| Folder | What's in it |
| --- | --- |
| `src/xlsx` | Reads and writes .xlsx files. No browser or React code |
| `src/editor` | The editor: Univer, its theme, the receipt, changes, stamps, help, and print |
| `src/components` | What's around the editor: the sheet for guests (`guest-sheet.tsx`), the Files menu, the start hint, and the frame the server sends |
| `src/files` | Opening files in a worker, the browser's own storage, and uploads (`arrivals.ts` for new workbooks) |
| `src/functions` | Your own functions |
| `src/workbook` | Stamps, charts, versions, and saving |
| `src/server` | Every server function, and the checks on membership and roles |
| `src/routes` | Pages |
| `tests` | Tests, with small workbooks in `tests/files` |

## How it's stored

- Without an account, workbooks are in the browser's IndexedDB. Nothing is sent. An empty workbook is stored with its first change, and then moves from `/` to its own address, `/sheet/…`.
- The browser remembers the workbook used last and the place in it, and `/` opens it again. For members, `/` goes to the list of workbooks.
- With an account, a new workbook opens at once from the browser and is uploaded behind the sheet. It stays in IndexedDB until the workspace has all of it, and the next visit goes on with an upload that was cut off.
- With an account, the database holds records, and private Storage holds contents and original files, compressed in the browser. Local preview and the published app use the same Storage.
- Trash is emptied when a list is opened, 30 days after a workbook was deleted. There are no scheduled tasks.
- A workspace sends at most 60 emails a day. In local preview, emails are in Email → Local and are never sent.
- A lock from a stamp is a courtesy in the editor. The stamp also remembers what the range and everything it depends on looked like, so a change made any other way shows as out of date.

## Known differences from Excel

Results that Excel saved stay until something they depend on is edited. These can come out differently after that, and the receipt lists them: `INDIRECT` with a table reference, `FREQUENCY` in some array formulas, and rare `TEXT` formats.

## Fonts

All are under the SIL Open Font License 1.1 and are served by the app itself.

| Font | Used for |
| --- | --- |
| [Archivo](https://github.com/Omnibus-Type/Archivo) | The interface |
| [Libre Caslon Condensed](https://github.com/ertekinno/libre-caslon-condensed) | Headings |
| [Carlito](https://github.com/googlefonts/carlito) | Cells in Calibri, where Calibri isn't installed; the widths are the same |

## Libraries

The grid and its formulas are [Univer](https://github.com/dream-num/univer), copyright DreamNum Co., Ltd., under the Apache License 2.0. Only its open-source packages are used, never `@univerjs-pro`. Its license and the licenses of all other packages are in [`public/licenses.txt`](public/licenses.txt), which is published with the app.

ExcelJS isn't used. Tests showed that it drops parts of real files, so `src/xlsx` reads and writes the XML itself.

| Library | License |
| --- | --- |
| Univer 1.7: `presets`, `engine-formula`, and the presets for sheets core, conditional formatting, data validation, drawing, filter, find and replace, hyperlink, note, sort, and table | Apache-2.0 |
| React, React DOM | MIT |
| TanStack Start, Router, Query | MIT |
| Better Auth | MIT |
| Drizzle ORM | Apache-2.0 |
| Radix UI | MIT |
| Lucide icons | ISC |
| fflate (zip) | MIT |
| numfmt (number formats) | MIT |
| idb (IndexedDB) | ISC |
| Noble hashes | MIT |
| bcryptjs | BSD-3-Clause |
| class-variance-authority | Apache-2.0 |
| clsx, tailwind-merge, Tailwind CSS | MIT |
| next-themes, Sonner | MIT |
