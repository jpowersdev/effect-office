# `@jpowersdev/effect-office-cli`

Standalone `office` CLI for `@jpowersdev/effect-office` (requires Node.js `>= 24`).

## Install

```sh
pnpm add -g @jpowersdev/effect-office-cli
```

## Commands

- `office detect <file> [--json]` — sniff format, MIME type, and canonical extension
- `office inspect <file> [--json]` — inspect metadata, sheets, slide layouts/placeholder slots, PDF forms, and attachments
- `office read <file> [--format md|html|text|json|csv] [--sheet <name>]` — extract readable content
- `office convert <input> <output> [--to markdown|html|docx|odt|epub|pdf]` — convert across formats
- `office replace <file> <search> <replacement> -o <out> | --in-place` — preserve formatting while replacing text
- `office patch <file> --spec <patch.json|-> -o <out> | --in-place` — apply Schema-validated declarative batch edits
- `office diff <left> <right> [--sheet <name>] [--exit-code] [--json]` — semantic diff
- `office check <file> [--password <pw>] [--json]` — validate file decodability
- `office template <add|list|inspect|remove|new>` — manage `.potx`/`.dotx`/`.xltx` template registries
- `office run <script.ts> [args...]` — run standalone TypeScript scripts with `@jpowersdev/effect-office` and `effect` pre-resolved
- `office skill` — print the bundled [SKILL.md](./SKILL.md) for coding agents
