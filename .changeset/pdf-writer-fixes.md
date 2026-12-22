---
"@jpowersdev/effect-office": minor
---

Fix PDF writing and form reading bugs.

- `Pdf.encode` no longer writes `/Producer (effect-office)` into every file; it writes an `/Info` dictionary only for metadata the document sets.
- Paragraph styles pick the matching standard font for every family: serif bold, italic and bold italic use Times-Bold, Times-Italic and Times-BoldItalic (they rendered as Times-Roman), and bold italic uses Helvetica-BoldOblique or Courier-BoldOblique (the italic was dropped).
- `Pdf.formFields` reads `/FT /Sig` fields as `type: "signature"`, with `value` telling whether the field is signed. They were read as `"button"`. `FormField["type"]` gains `"signature"`, so an exhaustive match on it needs a new case.
- `Pdf.fillForm` never writes a value into a signature field.
