import type { EditorSession } from './session';

/**
 * Hands what was typed into the frame to the editor. Until the last moment
 * the frame's own field has the keyboard, so no keystroke falls between.
 */
export async function takeEarly(session: EditorSession): Promise<void> {
  const early = window.quadrilleEarly?.now;
  if (!early) return;
  const { field } = early;
  // An input method is in the middle of a word.
  if (early.composing)
    await new Promise((done) => {
      field.addEventListener('compositionend', () => setTimeout(done), { once: true });
    });
  const hadFocus = document.activeElement === field;
  // The frame counts from the selected cell, which is A1 in a new workbook.
  const at = session.workbook.getActiveRange();
  const row = at?.getRow() ?? 0;
  const column = at?.getColumn() ?? 0;
  for (const cell of early.cells)
    session.enter(row + cell.row, column + cell.column, cell.text);
  early.end();
  if (hadFocus || field.value)
    session.goOn(row + early.row, column + early.column, field.value);
}
