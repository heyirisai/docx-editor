---
'@eigenpal/docx-editor-core': patch
---

A line feed inside a text run (`w:t`) now opens as a line break and saves as `w:br`, so the editor and Word show the same lines. A raw `\n` inserted by code while editing is painted as a space, as Word shows it, instead of overlapping the lines below. Line breaks inside tracked changes now keep their tracked mark and save correctly.
