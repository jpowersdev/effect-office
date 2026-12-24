---
"@jpowersdev/effect-office": minor
---

Lines break where Unicode's line breaking rules (UAX #14) say, in PDFs, in `Font.breakLines` and when text is fitted to slides:

- Thai, Lao, Khmer and Burmese, which have no spaces between words, break between words. The words come from the `Intl.Segmenter` of the runtime. Before, words were cut wherever the line was full.
- Japanese lines no longer start with a small kana, such as the ゃ of きゃ.
- Lines can also end after a slash or a question mark inside a word, as in web addresses, and in Tibetan, Balinese, Javanese and other scripts where they do.

Existing documents with such text can get other line breaks.
