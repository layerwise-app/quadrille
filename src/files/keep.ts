import { loadLocalRaw, removeLocal } from './local-store';
import { addToWorkspace } from './remote';

/**
 * Moves a workbook from this browser to a workspace. The copy here is removed
 * only after the server has the whole workbook.
 */
export async function keepInWorkspace(
  localId: string,
  workspaceId: string,
  add: typeof addToWorkspace = addToWorkspace
): Promise<string> {
  const book = await loadLocalRaw(localId);
  if (!book) throw new Error('This workbook isn’t in this browser any more.');
  const id = await add(workspaceId, null, book.name, book.doc, book.original);
  await removeLocal(localId);
  return id;
}
