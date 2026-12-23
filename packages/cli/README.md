# `@jpowersdev/effect-office-cli`

Standalone `office` CLI for `@jpowersdev/effect-office` (requires Node.js `>= 24`).

## Install

```sh
pnpm add -g @jpowersdev/effect-office-cli
```

## Commands

- `office detect <file> [--json]` — sniff format, MIME type, and canonical extension
- `office inspect <file> [--password <pw>] [--json]` — inspect metadata, sheets, slide layouts/placeholder slots, PDF forms, and attachments
- `office read <file> [--format md|html|text|json|csv] [--sheet <name>] [--limit <n>] [--password <pw>]` — extract readable content
- `office convert <input> <output> [--to markdown|html|docx|odt|epub|pdf] [--password <pw>]` — convert across formats
- `office render <file.pdf> <output.png|.jpg> [--pages 1,3-5] [--dpi <n>] [--width <px>] [--height <px>] [--quality <n>] [--password <pw>]` — draw PDF pages as images
- `office replace <file> <search> <replacement> -o <out> | --in-place` — preserve formatting while replacing text
- `office patch <file> --spec <patch.json|-> -o <out> | --in-place [--password <pw>] [--allow-decrypt]` — apply Schema-validated declarative batch edits
- `office diff <left> <right> [--sheet <name>] [--exit-code] [--json]` — semantic diff
- `office check <file> [--password <pw>] [--json]` — validate file decodability
- `office template <add|list|inspect|remove|new>` — manage `.potx`/`.dotx`/`.xltx` template registries
- `office run <script.ts> [args...]` — run standalone TypeScript/JavaScript scripts with `@jpowersdev/effect-office` and `effect` pre-resolved
- `office skill` — print the bundled [SKILL.md](./SKILL.md) for coding agents
