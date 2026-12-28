export type Sample = { id: string; file: string; name: string; about: string };

/**
 * The workbooks on the home page. To replace 1, put your .xlsx file in
 * public/samples and change its line here.
 */
export const samples: Sample[] = [
  {
    id: 'rental-quote',
    file: 'Rental quote.xlsx',
    name: 'Rental quote',
    about: 'Line items, quantity discounts, a deposit, and tax'
  },
  {
    id: 'stock-count',
    file: 'Stock count.xlsx',
    name: 'Stock count',
    about: '340 fixtures and cables, with what’s short'
  },
  {
    id: 'season-budget',
    file: 'Season budget.xlsx',
    name: 'Season budget',
    about: '12 months of plan and actual, approved by month'
  },
  {
    id: 'crew-schedule',
    file: 'Crew schedule.xlsx',
    name: 'Crew schedule',
    about: '6 weeks of load-ins, with clashes marked'
  }
];
