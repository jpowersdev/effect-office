// GitHub web code viewer construct grouping with every color mapped directly to effect-office palette siblings:
// Word (#185ABD / #41A5EE / #93C5FD / #103F91), Excel (#107C41 / #33C481),
// PowerPoint (#C43E1C / #ED6C47), Calendar (#B45309 / #F59E0B), Mail (#6D28D9 / #A78BFA), PDF (#B91C1C / #EF4444).

export const officeFluentDark = {
  "name": "effect-office-dark",
  "type": "dark",
  "colors": {
    "editor.background": "#0d1526",
    "editor.foreground": "#e2e8f0",
    "terminal.background": "#0d1526",
    "terminal.foreground": "#e2e8f0",
    "editorGroupHeader.tabsBackground": "#0a101d",
    "tab.activeBackground": "#0d1526",
    "tab.activeForeground": "#e2e8f0",
    "tab.activeBorderTop": "#2b7cd3",
    "titleBar.activeBackground": "#0a101d",
    "titleBar.activeForeground": "#94a3b8",
    "panel.border": "#1e293b",
    "editor.lineHighlightBackground": "#13203a",
    "editor.selectionBackground": "#185abd55"
  },
  "tokenColors": [
    {
      "scope": [
        "comment",
        "punctuation.definition.comment",
        "string.comment"
      ],
      "settings": {
        "foreground": "#64748b"
      }
    },
    {
      "scope": [
        "constant.other.placeholder",
        "constant.character"
      ],
      "settings": {
        "foreground": "#ed6c47"
      }
    },
    {
      "scope": [
        "constant",
        "entity.name.constant",
        "variable.other.constant",
        "variable.other.enummember",
        "variable.language",
        "entity"
      ],
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": [
        "entity.name",
        "meta.export.default",
        "meta.definition.variable"
      ],
      "settings": {
        "foreground": "#f3b46b"
      }
    },
    {
      "scope": [
        "variable.parameter.function",
        "meta.jsx.children",
        "meta.block",
        "meta.tag.attributes",
        "entity.name.constant",
        "meta.object.member",
        "meta.embedded.expression"
      ],
      "settings": {
        "foreground": "#e2e8f0"
      }
    },
    {
      "scope": "entity.name.function",
      "settings": {
        "foreground": "#a78bfa"
      }
    },
    {
      "scope": [
        "entity.name.tag",
        "support.class.component"
      ],
      "settings": {
        "foreground": "#33c481"
      }
    },
    {
      "scope": "keyword",
      "settings": {
        "foreground": "#ed6c47"
      }
    },
    {
      "scope": [
        "storage",
        "storage.type"
      ],
      "settings": {
        "foreground": "#ed6c47"
      }
    },
    {
      "scope": [
        "storage.modifier.package",
        "storage.modifier.import",
        "storage.type.java"
      ],
      "settings": {
        "foreground": "#e2e8f0"
      }
    },
    {
      "scope": [
        "string",
        "string punctuation.section.embedded source"
      ],
      "settings": {
        "foreground": "#93c5fd"
      }
    },
    {
      "scope": "support",
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": "meta.property-name",
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": "variable",
      "settings": {
        "foreground": "#f3b46b"
      }
    },
    {
      "scope": "variable.other",
      "settings": {
        "foreground": "#e2e8f0"
      }
    },
    {
      "scope": "invalid.broken",
      "settings": {
        "fontStyle": "italic",
        "foreground": "#ef4444"
      }
    },
    {
      "scope": "invalid.deprecated",
      "settings": {
        "fontStyle": "italic",
        "foreground": "#ef4444"
      }
    },
    {
      "scope": "invalid.illegal",
      "settings": {
        "fontStyle": "italic",
        "foreground": "#ef4444"
      }
    },
    {
      "scope": "invalid.unimplemented",
      "settings": {
        "fontStyle": "italic",
        "foreground": "#ef4444"
      }
    },
    {
      "scope": "carriage-return",
      "settings": {
        "background": "#ed6c47",
        "content": "^M",
        "fontStyle": "italic underline",
        "foreground": "#f0f6fc"
      }
    },
    {
      "scope": "message.error",
      "settings": {
        "foreground": "#ef4444"
      }
    },
    {
      "scope": "string variable",
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": [
        "source.regexp",
        "string.regexp"
      ],
      "settings": {
        "foreground": "#93c5fd"
      }
    },
    {
      "scope": [
        "string.regexp.character-class",
        "string.regexp constant.character.escape",
        "string.regexp source.ruby.embedded",
        "string.regexp string.regexp.arbitrary-repitition"
      ],
      "settings": {
        "foreground": "#93c5fd"
      }
    },
    {
      "scope": "string.regexp constant.character.escape",
      "settings": {
        "fontStyle": "bold",
        "foreground": "#33c481"
      }
    },
    {
      "scope": "support.constant",
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": "support.variable",
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": "support.type.property-name.json",
      "settings": {
        "foreground": "#33c481"
      }
    },
    {
      "scope": "meta.module-reference",
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": "punctuation.definition.list.begin.markdown",
      "settings": {
        "foreground": "#f3b46b"
      }
    },
    {
      "scope": [
        "markup.heading",
        "markup.heading entity.name"
      ],
      "settings": {
        "fontStyle": "bold",
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": "markup.quote",
      "settings": {
        "foreground": "#33c481"
      }
    },
    {
      "scope": "markup.italic",
      "settings": {
        "fontStyle": "italic",
        "foreground": "#e2e8f0"
      }
    },
    {
      "scope": "markup.bold",
      "settings": {
        "fontStyle": "bold",
        "foreground": "#e2e8f0"
      }
    },
    {
      "scope": [
        "markup.underline"
      ],
      "settings": {
        "fontStyle": "underline"
      }
    },
    {
      "scope": [
        "markup.strikethrough"
      ],
      "settings": {
        "fontStyle": "strikethrough"
      }
    },
    {
      "scope": "markup.inline.raw",
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": [
        "markup.deleted",
        "meta.diff.header.from-file",
        "punctuation.definition.deleted"
      ],
      "settings": {
        "background": "#490202",
        "foreground": "#ef4444"
      }
    },
    {
      "scope": [
        "punctuation.section.embedded"
      ],
      "settings": {
        "foreground": "#ed6c47"
      }
    },
    {
      "scope": [
        "markup.inserted",
        "meta.diff.header.to-file",
        "punctuation.definition.inserted"
      ],
      "settings": {
        "background": "#04260f",
        "foreground": "#33c481"
      }
    },
    {
      "scope": [
        "markup.changed",
        "punctuation.definition.changed"
      ],
      "settings": {
        "background": "#5a1e02",
        "foreground": "#f3b46b"
      }
    },
    {
      "scope": [
        "markup.ignored",
        "markup.untracked"
      ],
      "settings": {
        "background": "#41a5ee",
        "foreground": "#13203a"
      }
    },
    {
      "scope": "meta.diff.range",
      "settings": {
        "fontStyle": "bold",
        "foreground": "#a78bfa"
      }
    },
    {
      "scope": "meta.diff.header",
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": "meta.separator",
      "settings": {
        "fontStyle": "bold",
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": "meta.output",
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": [
        "brackethighlighter.tag",
        "brackethighlighter.curly",
        "brackethighlighter.round",
        "brackethighlighter.square",
        "brackethighlighter.angle",
        "brackethighlighter.quote"
      ],
      "settings": {
        "foreground": "#64748b"
      }
    },
    {
      "scope": "brackethighlighter.unmatched",
      "settings": {
        "foreground": "#ef4444"
      }
    },
    {
      "scope": [
        "constant.other.reference.link",
        "string.other.link"
      ],
      "settings": {
        "foreground": "#93c5fd"
      }
    },
    {
      "scope": [
        "meta.definition.variable variable.other.constant",
        "variable.other.constant"
      ],
      "settings": {
        "foreground": "#e2e8f0"
      }
    },
    {
      "scope": [
        "variable.other.readwrite.alias",
        "variable.other.object"
      ],
      "settings": {
        "foreground": "#f3b46b"
      }
    },
    {
      "scope": [
        "meta.object-literal.key",
        "variable.other.property",
        "variable.other.object.property"
      ],
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": [
        "keyword.operator.assignment",
        "keyword.operator.comparison",
        "keyword.operator.relational",
        "keyword.operator.logical",
        "keyword.operator.arithmetic",
        "keyword.generator.asterisk",
        "storage.type.function.arrow"
      ],
      "settings": {
        "foreground": "#41a5ee"
      }
    },
    {
      "scope": [
        "string constant.character.escape"
      ],
      "settings": {
        "foreground": "#93c5fd"
      }
    }
  ]
}

export const officeFluentLight = {
  "name": "effect-office-light",
  "type": "light",
  "colors": {
    "editor.background": "#dce3ee",
    "editor.foreground": "#141d2e",
    "terminal.background": "#dce3ee",
    "terminal.foreground": "#141d2e",
    "editorGroupHeader.tabsBackground": "#d1daea",
    "tab.activeBackground": "#dce3ee",
    "tab.activeForeground": "#141d2e",
    "tab.activeBorderTop": "#185abd",
    "titleBar.activeBackground": "#d1daea",
    "titleBar.activeForeground": "#4d5c73",
    "panel.border": "#c5d0e1",
    "editor.lineHighlightBackground": "#d0d9e8",
    "editor.selectionBackground": "#185abd4d"
  },
  "tokenColors": [
    {
      "scope": [
        "comment",
        "punctuation.definition.comment",
        "string.comment"
      ],
      "settings": {
        "foreground": "#52627a"
      }
    },
    {
      "scope": [
        "constant.other.placeholder",
        "constant.character"
      ],
      "settings": {
        "foreground": "#b83716"
      }
    },
    {
      "scope": [
        "constant",
        "entity.name.constant",
        "variable.other.constant",
        "variable.other.enummember",
        "variable.language",
        "entity"
      ],
      "settings": {
        "foreground": "#1551ab"
      }
    },
    {
      "scope": [
        "entity.name",
        "meta.export.default",
        "meta.definition.variable"
      ],
      "settings": {
        "foreground": "#9a4607"
      }
    },
    {
      "scope": [
        "variable.parameter.function",
        "meta.jsx.children",
        "meta.block",
        "meta.tag.attributes",
        "entity.name.constant",
        "meta.object.member",
        "meta.embedded.expression"
      ],
      "settings": {
        "foreground": "#141d2e"
      }
    },
    {
      "scope": "entity.name.function",
      "settings": {
        "foreground": "#6023c4"
      }
    },
    {
      "scope": [
        "entity.name.tag",
        "support.class.component"
      ],
      "settings": {
        "foreground": "#0d6d38"
      }
    },
    {
      "scope": "keyword",
      "settings": {
        "foreground": "#b83716"
      }
    },
    {
      "scope": [
        "storage",
        "storage.type"
      ],
      "settings": {
        "foreground": "#b83716"
      }
    },
    {
      "scope": [
        "storage.modifier.package",
        "storage.modifier.import",
        "storage.type.java"
      ],
      "settings": {
        "foreground": "#0f172a"
      }
    },
    {
      "scope": [
        "string",
        "string punctuation.section.embedded source"
      ],
      "settings": {
        "foreground": "#103f91"
      }
    },
    {
      "scope": "support",
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": "meta.property-name",
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": "variable",
      "settings": {
        "foreground": "#b45309"
      }
    },
    {
      "scope": "variable.other",
      "settings": {
        "foreground": "#0f172a"
      }
    },
    {
      "scope": "invalid.broken",
      "settings": {
        "fontStyle": "italic",
        "foreground": "#b91c1c"
      }
    },
    {
      "scope": "invalid.deprecated",
      "settings": {
        "fontStyle": "italic",
        "foreground": "#b91c1c"
      }
    },
    {
      "scope": "invalid.illegal",
      "settings": {
        "fontStyle": "italic",
        "foreground": "#b91c1c"
      }
    },
    {
      "scope": "invalid.unimplemented",
      "settings": {
        "fontStyle": "italic",
        "foreground": "#b91c1c"
      }
    },
    {
      "scope": "carriage-return",
      "settings": {
        "background": "#c43e1c",
        "content": "^M",
        "fontStyle": "italic underline",
        "foreground": "#f6f8fa"
      }
    },
    {
      "scope": "message.error",
      "settings": {
        "foreground": "#b91c1c"
      }
    },
    {
      "scope": "string variable",
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": [
        "source.regexp",
        "string.regexp"
      ],
      "settings": {
        "foreground": "#103f91"
      }
    },
    {
      "scope": [
        "string.regexp.character-class",
        "string.regexp constant.character.escape",
        "string.regexp source.ruby.embedded",
        "string.regexp string.regexp.arbitrary-repitition"
      ],
      "settings": {
        "foreground": "#103f91"
      }
    },
    {
      "scope": "string.regexp constant.character.escape",
      "settings": {
        "fontStyle": "bold",
        "foreground": "#107c41"
      }
    },
    {
      "scope": "support.constant",
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": "support.variable",
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": "support.type.property-name.json",
      "settings": {
        "foreground": "#107c41"
      }
    },
    {
      "scope": "meta.module-reference",
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": "punctuation.definition.list.begin.markdown",
      "settings": {
        "foreground": "#b45309"
      }
    },
    {
      "scope": [
        "markup.heading",
        "markup.heading entity.name"
      ],
      "settings": {
        "fontStyle": "bold",
        "foreground": "#185abd"
      }
    },
    {
      "scope": "markup.quote",
      "settings": {
        "foreground": "#107c41"
      }
    },
    {
      "scope": "markup.italic",
      "settings": {
        "fontStyle": "italic",
        "foreground": "#0f172a"
      }
    },
    {
      "scope": "markup.bold",
      "settings": {
        "fontStyle": "bold",
        "foreground": "#0f172a"
      }
    },
    {
      "scope": [
        "markup.underline"
      ],
      "settings": {
        "fontStyle": "underline"
      }
    },
    {
      "scope": [
        "markup.strikethrough"
      ],
      "settings": {
        "fontStyle": "strikethrough"
      }
    },
    {
      "scope": "markup.inline.raw",
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": [
        "markup.deleted",
        "meta.diff.header.from-file",
        "punctuation.definition.deleted"
      ],
      "settings": {
        "background": "#ffebe9",
        "foreground": "#b91c1c"
      }
    },
    {
      "scope": [
        "punctuation.section.embedded"
      ],
      "settings": {
        "foreground": "#c43e1c"
      }
    },
    {
      "scope": [
        "markup.inserted",
        "meta.diff.header.to-file",
        "punctuation.definition.inserted"
      ],
      "settings": {
        "background": "#dafbe1",
        "foreground": "#107c41"
      }
    },
    {
      "scope": [
        "markup.changed",
        "punctuation.definition.changed"
      ],
      "settings": {
        "background": "#ffd8b5",
        "foreground": "#b45309"
      }
    },
    {
      "scope": [
        "markup.ignored",
        "markup.untracked"
      ],
      "settings": {
        "background": "#185abd",
        "foreground": "#eaeef2"
      }
    },
    {
      "scope": "meta.diff.range",
      "settings": {
        "fontStyle": "bold",
        "foreground": "#6d28d9"
      }
    },
    {
      "scope": "meta.diff.header",
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": "meta.separator",
      "settings": {
        "fontStyle": "bold",
        "foreground": "#185abd"
      }
    },
    {
      "scope": "meta.output",
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": [
        "brackethighlighter.tag",
        "brackethighlighter.curly",
        "brackethighlighter.round",
        "brackethighlighter.square",
        "brackethighlighter.angle",
        "brackethighlighter.quote"
      ],
      "settings": {
        "foreground": "#64748b"
      }
    },
    {
      "scope": "brackethighlighter.unmatched",
      "settings": {
        "foreground": "#b91c1c"
      }
    },
    {
      "scope": [
        "constant.other.reference.link",
        "string.other.link"
      ],
      "settings": {
        "foreground": "#103f91"
      }
    },
    {
      "scope": [
        "meta.definition.variable variable.other.constant",
        "variable.other.constant"
      ],
      "settings": {
        "foreground": "#0f172a"
      }
    },
    {
      "scope": [
        "variable.other.readwrite.alias",
        "variable.other.object"
      ],
      "settings": {
        "foreground": "#b45309"
      }
    },
    {
      "scope": [
        "meta.object-literal.key",
        "variable.other.property",
        "variable.other.object.property"
      ],
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": [
        "keyword.operator.assignment",
        "keyword.operator.comparison",
        "keyword.operator.relational",
        "keyword.operator.logical",
        "keyword.operator.arithmetic",
        "keyword.generator.asterisk",
        "storage.type.function.arrow"
      ],
      "settings": {
        "foreground": "#185abd"
      }
    },
    {
      "scope": [
        "string constant.character.escape"
      ],
      "settings": {
        "foreground": "#103f91"
      }
    }
  ]
}
