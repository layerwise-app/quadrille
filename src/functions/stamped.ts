import type { SheetFunction } from './types';

const STAMPED: SheetFunction = {
  name: 'STAMPED',
  description:
    'TRUE while the range has a valid stamp of approval. It turns FALSE as soon as something the range depends on changes.',
  arguments: [
    {
      name: 'range',
      description: 'The range that needs approval',
      example: 'B4:G12',
      address: true
    }
  ],
  run: ([range], { isStamped }) => isStamped(String(range ?? ''))
};

export default STAMPED;
