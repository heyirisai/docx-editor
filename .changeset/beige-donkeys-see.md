---
'@eigenpal/docx-editor-react': patch
'@eigenpal/docx-editor-core': patch
---

Toolbar pickers no longer re-render on every keystroke. Selection state (`extractSelectionState` / `onSelectionChange`) now reports the formatting of the first text inside a range selection, so the toolbar shows the selected text's font, size and other text formatting instead of that of the text before it.
