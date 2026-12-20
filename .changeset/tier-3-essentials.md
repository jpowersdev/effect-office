---
"@jpowersdev/effect-office": minor
---

Add Tier 3 essential capabilities and full streaming read/write support across `Pdf`, `Xlsx`, `Ods`, `Vcard`, and `Ical`:

- **PDF AES-256 (V5 / R5–R6) decryption:** Support Standard Security Handler V5 / R5 (SHA-256) and V5 / R6 (ISO 32000-2 Algorithm 2.B) using zero-dependency Web Crypto (`crypto.subtle`), supporting both user and owner passwords, `/Perms` integrity verification, and `/StmF`/`/StrF` crypt filter resolution.
- **XLSX `<cols>` and shared-formula shifting:** Shift and split `<cols>` column definitions on `Xlsx.insertColumns` / `Xlsx.deleteColumns`, expand shared-formula slave cells (`<f t="shared" si="..."/>`) in `Xlsx.cells` / `Xlsx.cell`, and materialize & shift shared-formula groups accurately on both edited and cross-sheet structural edits.
- **Streaming XLSX writer & reader (`Xlsx.encodeStream`, `Xlsx.streamRows`, `Xlsx.streamRecords`):** Stream large multi-sheet `.xlsx` workbooks directly into `Stream<Uint8Array, OfficeError | E, R>` via `effect/encoding/Zip`, and stream rows or `Schema`-validated records (with cell-addressed errors) out of `.xlsx` worksheets via `Zip.decode()` + `Xml.elements()` without buffering the worksheet DOM.
- **Streaming ODS writer & reader (`Ods.encodeStream`, `Ods.streamRows`, `Ods.streamRecords`):** Stream `.ods` archives with uncompressed `mimetype` first and single-pass O(1) streaming row/record reading from either `Uint8Array` or `Stream<Uint8Array>`.
- **Streaming vCard & iCalendar (`Vcard` & `Ical` `decodeStream`, `encodeStream`, `decodeChannel`, `encodeChannel`):** Incrementally decode and encode arbitrarily large `.vcf` address books and `.ics` calendars across chunk boundaries with O(1) memory per contact or calendar component.
