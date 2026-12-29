import { useNavigate } from '@tanstack/react-router';
import { useCallback } from 'react';
import { config } from '~/quadrille.config';
import { newWorkbook } from '~/workbook/doc';
import type { OpenedWorkbook } from './opening';

export const UNTITLED = 'Untitled workbook';

export const blankWorkbook = (): OpenedWorkbook => ({
  name: UNTITLED,
  doc: newWorkbook(UNTITLED, config.fonts.cells, config.fonts.cellSize),
  original: null
});

/** Where an empty workbook is until its first change */
export const isBlankAddress = (path: string) =>
  path === '/' || path === '/sheet/new';

/** Starts an empty workbook without an account. */
export function useNewWorkbook(): () => void {
  const navigate = useNavigate();
  return useCallback(
    () => void navigate({ to: '/sheet/$id', params: { id: 'new' } }),
    [navigate]
  );
}
