import type { Mark } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';

/**
 * The marks that describe the current selection for toolbar state.
 *
 * For a caret this is the stored marks or the marks at the caret. For a
 * non-empty range, `$from.marks()` returns the LEFT-side marks when `from`
 * sits on a mark boundary, so the marks of the first text node inside the
 * range are used instead.
 */
export function marksAtSelection(state: EditorState): readonly Mark[] {
  if (state.storedMarks) return state.storedMarks;
  const { empty, $from, from, to } = state.selection;
  if (empty) return $from.marks();
  let inside: readonly Mark[] | null = null;
  state.doc.nodesBetween(from, to, (node) => {
    if (inside) return false;
    if (node.isText) {
      inside = node.marks;
      return false;
    }
    return true;
  });
  return inside ?? $from.marks();
}
