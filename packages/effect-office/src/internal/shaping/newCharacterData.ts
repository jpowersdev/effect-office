/**
 * The characters that Unicode 18.0.0 added, for JavaScript engines that do not know them yet.
 *
 * Each run is the distance from the end of the last one, how many more characters it has, and
 * their general category with the index of their script in `newScripts` above it, all in
 * hexadecimal.
 *
 * @internal
 */
export const newCharacterRuns =
  "558:26 33-1:26 3c-1:4c 58a-1:6c f8a-1:c d-4:c 59f:6 e-2:86 23-2:17 d9c-1:15 1:16 1:12 797a:89 5:89 38a-1:89 5c4e-4:86 70a-1:b8 1-4:ac a-15:a7 2-9:ac c11:c7 2e6:ec 1:e7 67e:10e 6-a:10e d1-57:10e 1-a3:12e 1-3a:10e 6650-4:147 45-1:167 e0-391:187 f-32:187 1f51:1a7 1-4:1c7 40:1c7 1d6a-2:1a 9-2:19 12-c:19 22a-1:c c3-14:1a 51-2:a 1-7:1a 1-1:c 1-1:1a 1:a 1-1f:1a 1-1:a 425:5 45a-1c:19 403-5:85 7-14:85 1:89 1-6:85 1:89 1:85 1:89 1-1:85 1:89 1-2:85 1:89 1-15:85 1:89 1:85 1:89 1:85 1:89 1:85 1:89 1-2:85 1:89 1:85 1:89 1:85 1:89 1:85 1:89 1:85 1:89 1:85 1:89 1:85 1:89 1:85 1-1:87 f-6:85 37-25:86 1-1:1e6 1-a:86 11af:1a 52b:1a 101-1:1a 16-e:1a 28c-2:1a 3f:1a 11:1a e:1a e-1:1a bd24:207 117e2-2c3f:227"

export const newScripts = "Armn Hebr Orya Latn Arab Deva Beng Xsux Pcun Kits Tang Jurc Hira Kana Grek Hani Seal"

/** Pairs that mirror each other. */
export const newMirrors = "\u221d\u{1db10}\u2e62\u2e63\u{1db03}\u{1db04}\u{1db05}\u{1db06}\u{1db08}\u{1db09}"
