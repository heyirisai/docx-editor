---
'@eigenpal/docx-editor-core': patch
---

A line feed inside a text run or field result (`w:t`, a plain-text control value, or text inserted by code) is now painted as a space, as Word shows it, instead of overlapping the lines below. Line breaks and tabs inside tracked changes now keep their tracked mark, show as whitespace in the changes sidebar, and save inside the `w:ins`/`w:del`; links inside a tracked change are kept on save.
