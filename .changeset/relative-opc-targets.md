---
"@jpowersdev/effect-office": patch
---

Use standard relative `Target` paths in OPC `.rels` relationship files instead of root-relative leading-slash targets, fixing DOCX/XLSX/PPTX compatibility with macOS Cocoa readers (`textutil`, Preview, QuickLook, Pages, and TextEdit).
