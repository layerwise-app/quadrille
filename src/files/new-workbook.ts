import { useNavigate } from '@tanstack/react-router';
import { useCallback } from 'react';
import { newId } from '~/lib/ids';
import { config } from '~/quadrille.config';
import { newWorkbook } from '~/workbook/doc';
import { putOpened } from './opening';

/** Starts an empty workbook in this browser. */
export function useNewWorkbook(): () => void {
  const navigate = useNavigate();
  return useCallback(() => {
    const id = newId();
    const name = 'Untitled workbook';
    const doc = newWorkbook(name, config.fonts.cells, config.fonts.cellSize);
    putOpened(id, { name, doc, original: null });
    void import('./local-store').then(({ saveLocal }) =>
      saveLocal(id, name, doc, null)
    );
    void navigate({ to: '/sheet/$id', params: { id } });
  }, [navigate]);
}
