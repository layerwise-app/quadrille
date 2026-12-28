import { FormulaError, toNumber, type SheetFunction } from './types';

/** Finds a price in a list of quantity breaks. */
const TIERPRICE: SheetFunction = {
  name: 'TIERPRICE',
  description:
    'Finds the price for a quantity in a table of quantity breaks. The first column holds the smallest quantity for each price, and the last column holds the price.',
  arguments: [
    { name: 'quantity', description: 'How many are ordered', example: 'C8' },
    {
      name: 'table',
      description: 'Quantity breaks, smallest first, with prices on the right',
      example: "'Price list'!H5:I8"
    }
  ],
  run([quantity, table]) {
    const amount = toNumber(quantity);
    if (!Array.isArray(table)) throw new FormulaError('#VALUE!');
    let price: number | null = null;
    let best = -Infinity;
    for (const row of table) {
      const from = row[0];
      const value = row[row.length - 1];
      // Headings and empty rows inside the range are skipped.
      if (typeof from !== 'number' || typeof value !== 'number') continue;
      if (from <= amount && from >= best) {
        best = from;
        price = value;
      }
    }
    if (price === null) throw new FormulaError('#N/A');
    return price;
  }
};

export default TIERPRICE;
