---
"@jpowersdev/effect-office": minor
---

Files made to be nested very deeply no longer crash or hang the reader:

- Office, OpenDocument and EPUB files whose XML is nested more than 256 levels fail with an `OfficeError`. The limit was 1024, which overflowed the stack before it was reached.
- HTML keeps the text of elements nested more than 256 levels, without the nesting. It used to overflow the stack.
- A line of Markdown with many `-`, `*` or `_` markers is read at once. The time used to double with every marker.
