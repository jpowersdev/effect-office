---
"@jpowersdev/effect-office-cli": minor
---

Initial release of `@jpowersdev/effect-office-cli` (`office` CLI):

- Add standalone `office` commands: `detect`, `inspect`, `read`, `convert`, `replace`, `patch`, `diff`, `check`, `template`, `run`, and `skill`.
- Support Schema-validated declarative JSON patches (zero `eval`), local `.potx`/`.dotx`/`.xltx` template registries, and zero-setup `office run <script.ts>` execution with pre-resolved `@jpowersdev/effect-office` and `effect`.
- Bundle `SKILL.md` for coding agents (`office skill`).
