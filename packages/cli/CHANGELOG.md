# @jpowersdev/effect-office-cli

## 0.1.0

### Minor Changes

- [#11](https://github.com/jpowersdev/effect-office/pull/11) [`ecbe19b`](https://github.com/jpowersdev/effect-office/commit/ecbe19bf9ce6109a60a5dcc41afee461c21300f0) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Initial release of `@jpowersdev/effect-office-cli` (`office` CLI):
  
  - Add standalone `office` commands: `detect`, `inspect`, `read`, `convert`, `replace`, `patch`, `diff`, `check`, `template`, `run`, and `skill`.
  - Support Schema-validated declarative JSON patches (zero `eval`), local `.potx`/`.dotx`/`.xltx` template registries, and zero-setup `office run <script.ts>` execution with pre-resolved `@jpowersdev/effect-office` and `effect`.
  - Bundle `SKILL.md` for coding agents (`office skill`).

### Patch Changes

- Updated dependencies [[`e248fd6`](https://github.com/jpowersdev/effect-office/commit/e248fd69e918ea42f768ecd9fb8f657a3aaab4a6)]:
  - @jpowersdev/effect-office@0.4.0
