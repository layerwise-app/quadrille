import { useNavigate } from '@tanstack/react-router';
import { useCallback, useEffect } from 'react';
import { toast } from 'sonner';
import { blankWorkbook } from './new-workbook';
import { putOpened, useOpening, type OpenedWorkbook } from './opening';

/** While a page shows a workspace, dropped files and new workbooks go there. */
export function useWorkspaceFiles(
  userId: string,
  workspaceId: string | null,
  folderId: string | null
) {
  const { setDestination } = useOpening();
  const navigate = useNavigate();

  /** The editor opens at once; the upload goes on behind it. */
  const add = useCallback(
    async (opened: OpenedWorkbook) => {
      const { arrive } = await import('./arrivals');
      const id = await arrive({
        ...opened,
        userId,
        workspaceId: workspaceId!,
        folderId
      });
      putOpened(id, opened);
      return { to: '/dashboard/w/$id', params: { id } } as const;
    },
    [userId, workspaceId, folderId]
  );

  useEffect(() => {
    if (!workspaceId) return;
    setDestination(add);
    return () => setDestination(null);
  }, [workspaceId, add, setDestination]);

  const create = useCallback(async () => {
    if (!workspaceId) return;
    try {
      await navigate(await add(blankWorkbook()));
    } catch (error) {
      toast(error instanceof Error ? error.message : 'That didn’t work.');
    }
  }, [workspaceId, add, navigate]);

  return { create: workspaceId ? () => void create() : undefined };
}
