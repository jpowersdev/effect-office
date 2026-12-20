---
"@jpowersdev/effect-office": minor
---

Add Tier 3 essential capabilities across `Pdf` and `Xlsx`:

- **PDF AES-256 (V5 / R5–R6) decryption:** Support Standard Security Handler V5 / R5 (SHA-256) and V5 / R6 (ISO 32000-2 Algorithm 2.B) using zero-dependency Web Crypto (`crypto.subtle`), supporting both user and owner passwords, `/Perms` integrity verification, and `/StmF`/`/StrF` crypt filter resolution.
- **XLSX `<cols>` and shared-formula shifting:** Shift and split `<cols>` column definitions on `Xlsx.insertColumns` / `Xlsx.deleteColumns`, expand shared-formula slave cells (`<f t="shared" si="..."/>`) in `Xlsx.cells` / `Xlsx.cell`, and materialize & shift shared-formula groups accurately on both edited and cross-sheet structural edits.
- **Streaming XLSX writer (`Xlsx.encodeStream`):** Stream large multi-sheet `.xlsx` workbooks directly into `Stream<Uint8Array, OfficeError | E, R>` with O(1) row memory using inline-string XML chunks and Effect's streaming `Zip.encode()` channel, supporting metadata, column widths/visibility, frozen panes, header styling, dates, formulas, error cells, and sparse nulls.
