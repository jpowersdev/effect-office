---
"@jpowersdev/effect-office": patch
---

Text in scripts whose fonts have many rules, such as Arabic, Hindi and Urdu, is laid out faster. Which rules start at which glyphs is worked out once for each font instead of tried on every line. A damaged font that asks for more work than is allowed no longer makes text layout crash.
