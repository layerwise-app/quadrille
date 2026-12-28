/**
 * Everything about Quadrille you're likely to change, in 1 place: the name,
 * colors of the grid, fonts, limits, and which parts are on.
 *
 * Page colors and fonts are CSS variables in src/styles/design-system.css.
 * The grid is drawn on a canvas, which can't read them, so its colors are here.
 */
export type PaperColors = {
  paper: string;
  desk: string;
  ink: string;
  inkSoft: string;
  /** Lines between cells */
  line: string;
  /** Every 5th row */
  lineStrong: string;
  /** The red line between row numbers and cells */
  margin: string;
  pen: string;
  penWash: string;
};

export const config = {
  name: 'Quadrille',
  tagline: 'Open an Excel file, change it, and get it back intact.',

  colors: {
    light: {
      paper: '#fbfcff',
      desk: '#f1f3fa',
      ink: '#1a2142',
      inkSoft: '#535b7c',
      line: '#d3d8ef',
      lineStrong: '#a9b1de',
      margin: '#cf4456',
      pen: '#3444a4',
      penWash: '#e4e8f8'
    } satisfies PaperColors,
    dark: {
      paper: '#13172a',
      desk: '#0e1120',
      ink: '#dfe4f8',
      inkSoft: '#a3abcd',
      line: '#2b3254',
      lineStrong: '#475084',
      margin: '#d9606f',
      pen: '#9daaf2',
      penWash: '#232a4b'
    } satisfies PaperColors
  },

  fonts: {
    /** Row numbers, column letters, and the interface */
    interface: 'Archivo Variable',
    /** Text in new workbooks; Excel's default, so files look the same there */
    cells: 'Calibri',
    cellSize: 11
  },

  /** A stronger line under every Nth row */
  strongLineEvery: 5,

  limits: {
    maxFileBytes: 15_000_000,
    maxUnzippedBytes: 400_000_000,
    /** Compressed contents or original file saved in a workspace */
    maxStoredBytes: 30_000_000,
    maxCells: 300_000,
    maxMerges: 20_000,
    /** Images people insert, before they're stored in the workbook */
    maxImageBytes: 5_000_000
  },

  saving: {
    /** After the last change */
    idleSeconds: 2,
    /** During steady work */
    atMostEverySeconds: 10
  },

  pen: {
    /** How long the pen is held after the last change */
    holdSeconds: 60,
    /** How often others look for a newer copy */
    pollSeconds: 5
  },

  versions: { keep: 50 },
  trash: { keepDays: 30 },
  lists: { pageSize: 50 },
  invites: { validDays: 7 },
  email: { perWorkspacePerDay: 60 },

  /** Turn a part off and its buttons, pages, and routes go away. */
  features: {
    /** Sign-up, workspaces, and saving on the server */
    accounts: true,
    /** Links that let anyone look at a workbook */
    shareLinks: true,
    /** Approval stamps on ranges */
    stamps: true,
    samples: true,
    darkTheme: true
  }
} as const;

export type Config = typeof config;
