import { useNavigate } from '@tanstack/react-router';
import { useCallback, useEffect } from 'react';
import { toast } from 'sonner';
import { config } from '~/quadrille.config';
import { newWorkbook } from '~/workbook/doc';
import { RefusedFile } from './client';
import { putOpened, useOpening } from './opening';

/** While a page shows a workspace, dropped files and new workbooks go there. */
export function useWorkspaceFiles(
  workspaceId: string | null,
  folderId: string | null
) {
  const { setDestination } = useOpening();
  const navigate = useNavigate();

  useEffect(() => {
    if (!workspaceId) return;
    setDestination(async (opened) => {
      try {
        const { addToWorkspace } = await import('./remote');
        const id = await addToWorkspace(
          workspaceId,
          folderId,
          opened.name,
          opened.doc,
          opened.original
        );
        putOpened(id, opened);
        return { to: '/dashboard/w/$id', params: { id } };
      } catch (error) {
        throw new RefusedFile(
          'upload',
          `${error instanceof Error ? error.message : 'The upload didn’t work.'} To edit it without uploading, open it from the front page.`
        );
      }
    });
    return () => setDestination(null);
  }, [workspaceId, folderId, setDestination]);

  const create = useCallback(async () => {
    if (!workspaceId) return;
    const name = 'Untitled workbook';
    const doc = newWorkbook(name, config.fonts.cells, config.fonts.cellSize);
    try {
      const { addToWorkspace } = await import('./remote');
      const id = await addToWorkspace(workspaceId, folderId, name, doc, null);
      putOpened(id, { name, doc, original: null });
      await navigate({ to: '/dashboard/w/$id', params: { id } });
    } catch (error) {
      toast(error instanceof Error ? error.message : 'That didn’t work.');
    }
  }, [workspaceId, folderId, navigate]);

  return { create: () => void create() };
}
